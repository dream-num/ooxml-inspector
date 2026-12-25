import {
    DrawingMlError,
    type DrawingTextFont,
    readDrawingTextFontAttributes,
} from '@ooxml-inspector/drawingml';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '@ooxml-inspector/drawingml';
import type { DrawingTextListStyle } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { SlideContext } from '../common-slide/context.js';
import { type CustomerDataList, readCustomerDataList } from '../shared/customer-data.js';
import type { GuideListExtension } from '../shared/guides.js';
import { type SectionListExtension, readPresentationExtensions } from './extensions.js';
import { parseSlideId } from './slide-id.js';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_STRICT_NS,
    getRelTagAttr,
    isPresentationNs,
} from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import {
    parseBase64Binary,
    parsePercentage,
    parsePositiveCoordinate,
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readTextListStyle } from '../shared/text-list-style.js';

const SLIDE_SIZE_MIN = 914400;
const SLIDE_SIZE_MAX = 51206400;
const SLIDE_MASTER_ID_MIN = 2147483648;
const BOOKMARK_ID_SEED_MIN = 1;
const BOOKMARK_ID_SEED_MAX = 2147483647;

/**
 * 幻灯片预设尺寸类型（`ST_SlideSizeType`，ECMA-376 Part 1 §19.7.16）。
 * @public
 */
export type SlideSizeType =
    | 'screen4x3'
    | 'letter'
    | 'A4'
    | '35mm'
    | 'overhead'
    | 'banner'
    | 'custom'
    | 'ledger'
    | 'A3'
    | 'B4ISO'
    | 'B5ISO'
    | 'B4JIS'
    | 'B5JIS'
    | 'hagakiCard'
    | 'screen16x9'
    | 'screen16x10';

const SLIDE_SIZE_TYPES = new Set<string>([
    'screen4x3',
    'letter',
    'A4',
    '35mm',
    'overhead',
    'banner',
    'custom',
    'ledger',
    'A3',
    'B4ISO',
    'B5ISO',
    'B4JIS',
    'B5JIS',
    'hagakiCard',
    'screen16x9',
    'screen16x10',
]);

/**
 * OOXML 一致性类声明（`s:ST_ConformanceClass`，ECMA-376 Part 1 §22.9.2.2）。
 * @public
 */
export type PresentationConformance = 'strict' | 'transitional';

/**
 * 演示文稿顶层 `<p:extLst>` 的扩展条目联合类型。
 * @public
 */
export type PresentationExtension = UnknownExtension | GuideListExtension | SectionListExtension;

/**
 * 幻灯片母版引用条目（`<p:sldMasterId>`，ECMA-376 Part 1 §19.2.1.36 `CT_SlideMasterIdListEntry`）。
 * @public
 */
export interface SlideMasterIdEntry {
    readonly id: number | undefined;
    readonly rId: string;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 备注母版引用条目（`<p:notesMasterId>`，ECMA-376 Part 1 §19.2.1.20 `CT_NotesMasterIdListEntry`）。
 * @public
 */
export interface NotesMasterIdEntry {
    readonly rId: string;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 讲义母版引用条目（`<p:handoutMasterId>`，ECMA-376 Part 1 §19.2.1.14 `CT_HandoutMasterIdListEntry`）。
 * @public
 */
export interface HandoutMasterIdEntry {
    readonly rId: string;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 幻灯片引用条目（`<p:sldId>`，ECMA-376 Part 1 §19.2.1.33 `CT_SlideIdListEntry`）。
 * @public
 */
export interface SlideIdEntry {
    readonly id: number;
    readonly rId: string;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 幻灯片画布尺寸（`<p:sldSz>`，ECMA-376 Part 1 §19.2.1.39 `CT_SlideSize`，单位 EMU）。
 * @public
 */
export interface SlideSize {
    readonly cx: number;
    readonly cy: number;
    readonly type: SlideSizeType | undefined;
}

/**
 * 备注页尺寸（`<p:notesSz>`，ECMA-376 Part 1 §19.2.1.22 `a:CT_PositiveSize2D`，单位 EMU）。
 * @public
 */
export interface NotesSize {
    readonly cx: number;
    readonly cy: number;
}

/** 智能标记引用，仅保留关系 ID，不加载目标 Part。 @public */
export interface PresentationSmartTags {
    readonly rId: string;
}

/** 东亚文字行首、行尾禁则。保留显式空串和首尾空白。 @public */
export interface PresentationKinsoku {
    readonly lang: string | undefined;
    readonly invalStChars: string;
    readonly invalEndChars: string;
}

const CRYPT_PROVIDER_TYPES = ['rsaAES', 'rsaFull', 'custom'] as const;
const CRYPT_ALGORITHM_CLASSES = ['hash', 'custom'] as const;
const CRYPT_ALGORITHM_TYPES = ['typeAny', 'custom'] as const;

/** Transitional 加密提供程序类型（s:ST_CryptProv）。 @public */
export type PresentationCryptProviderType = (typeof CRYPT_PROVIDER_TYPES)[number];
/** Transitional 算法类别（s:ST_AlgClass）。 @public */
export type PresentationCryptAlgorithmClass = (typeof CRYPT_ALGORITHM_CLASSES)[number];
/** Transitional 算法类型（s:ST_AlgType）。 @public */
export type PresentationCryptAlgorithmType = (typeof CRYPT_ALGORITHM_TYPES)[number];

/** 修改验证声明。哈希值和盐值保留去除 XML 空白后的 Base64 字符串，不验证密码。 @public */
export interface PresentationModifyVerifier {
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinValue: number | undefined;
    /** 以下十二项仅用于 Transitional。 */
    readonly cryptProviderType: PresentationCryptProviderType | undefined;
    readonly cryptAlgorithmClass: PresentationCryptAlgorithmClass | undefined;
    readonly cryptAlgorithmType: PresentationCryptAlgorithmType | undefined;
    readonly cryptAlgorithmSid: number | undefined;
    readonly spinCount: number | undefined;
    readonly saltData: string | undefined;
    readonly hashData: string | undefined;
    readonly cryptProvider: string | undefined;
    readonly algIdExt: number | undefined;
    readonly algIdExtSource: string | undefined;
    readonly cryptProviderTypeExt: number | undefined;
    readonly cryptProviderTypeExtSource: string | undefined;
}

/** 自定义放映中的幻灯片引用，指向演示文稿 Part 的关系。 @public */
export interface CustomShowSlide {
    readonly rId: string;
}

const PHOTO_LAYOUTS = [
    'fitToSlide',
    '1pic',
    '2pic',
    '4pic',
    '1picTitle',
    '2picTitle',
    '4picTitle',
] as const;
const PHOTO_FRAMES = [
    'frameStyle1',
    'frameStyle2',
    'frameStyle3',
    'frameStyle4',
    'frameStyle5',
    'frameStyle6',
    'frameStyle7',
] as const;

/** 相册设置（ECMA-376 Part 1 §19.2.1.24），不补默认值或推断图片。 @public */
export interface PhotoAlbum {
    readonly bw: boolean | undefined;
    readonly showCaptions: boolean | undefined;
    readonly layout: (typeof PHOTO_LAYOUTS)[number] | undefined;
    readonly frame: (typeof PHOTO_FRAMES)[number] | undefined;
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/** 自定义放映定义。幻灯片按放映顺序排列，可重复引用同一页。 @public */
export interface CustomShow {
    readonly name: string;
    readonly id: number;
    readonly sldLst: readonly CustomShowSlide[];
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/**
 * 嵌入字体声明（ECMA-376 Part 1 §19.2.1.9）。各字形按原始 r:id 引用字体 Part。
 * @public
 */
export interface EmbeddedFont {
    readonly font: DrawingTextFont;
    readonly regular: { readonly rId: string } | undefined;
    readonly bold: { readonly rId: string } | undefined;
    readonly italic: { readonly rId: string } | undefined;
    readonly boldItalic: { readonly rId: string } | undefined;
}

/**
 * `ppt/presentation.xml`（`<p:presentation>`）的 1:1 忠实 Part Model。
 * @public
 */
export interface PresentationPart extends XmlPartModel {
    readonly sldMasterIds: readonly SlideMasterIdEntry[];
    readonly notesMasterId: NotesMasterIdEntry | undefined;
    readonly handoutMasterId: HandoutMasterIdEntry | undefined;
    readonly sldIds: readonly SlideIdEntry[];
    readonly sldSz: SlideSize | undefined;
    readonly notesSz: NotesSize;
    readonly smartTags: PresentationSmartTags | undefined;
    readonly embeddedFontLst: readonly EmbeddedFont[] | undefined;
    readonly photoAlbum: PhotoAlbum | undefined;
    readonly custDataLst: CustomerDataList | undefined;
    readonly custShowLst: readonly CustomShow[] | undefined;
    readonly kinsoku: PresentationKinsoku | undefined;
    readonly defaultTextStyle: DrawingTextListStyle | undefined;
    readonly modifyVerifier: PresentationModifyVerifier | undefined;
    /** 折算为千分之一百分点（`100000 === 100%`）。 */
    readonly serverZoom: number | undefined;
    readonly firstSlideNum: number | undefined;
    readonly showSpecialPlsOnTitleSld: boolean | undefined;
    readonly rtl: boolean | undefined;
    readonly removePersonalInfoOnSave: boolean | undefined;
    readonly compatMode: boolean | undefined;
    readonly strictFirstAndLastChars: boolean | undefined;
    readonly embedTrueTypeFonts: boolean | undefined;
    readonly saveSubsetFonts: boolean | undefined;
    readonly autoCompressPictures: boolean | undefined;
    readonly bookmarkIdSeed: number | undefined;
    readonly conformance: PresentationConformance | undefined;
    readonly extLst: readonly PresentationExtension[];
}

const CHILD_STAGE = new Map<string, number>([
    ['sldMasterIdLst', 1],
    ['notesMasterIdLst', 2],
    ['handoutMasterIdLst', 3],
    ['sldIdLst', 4],
    ['sldSz', 5],
    ['notesSz', 6],
    ['smartTags', 7],
    ['embeddedFontLst', 8],
    ['custShowLst', 9],
    ['photoAlbum', 10],
    ['custDataLst', 11],
    ['kinsoku', 12],
    ['defaultTextStyle', 13],
    ['modifyVerifier', 14],
    ['extLst', 15],
]);

function readModifyVerifier(ctx: SlideContext, tag: XmlStartTag): PresentationModifyVerifier {
    function optional<T>(name: string, parse: (raw: string) => T | undefined): T | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        return parse(raw) ?? ctx.fail(`Invalid modifyVerifier/@${name}`);
    }

    const legacy = {
        cryptProviderType: ctx.enumAttr(tag, 'cryptProviderType', CRYPT_PROVIDER_TYPES),
        cryptAlgorithmClass: ctx.enumAttr(tag, 'cryptAlgorithmClass', CRYPT_ALGORITHM_CLASSES),
        cryptAlgorithmType: ctx.enumAttr(tag, 'cryptAlgorithmType', CRYPT_ALGORITHM_TYPES),
        cryptAlgorithmSid: optional('cryptAlgorithmSid', parseUnsignedInt),
        spinCount: optional('spinCount', parseUnsignedInt),
        saltData: optional('saltData', parseBase64Binary),
        hashData: optional('hashData', parseBase64Binary),
        cryptProvider: tag.attr('cryptProvider'),
        algIdExt: optional('algIdExt', parseUnsignedInt),
        algIdExtSource: tag.attr('algIdExtSource'),
        cryptProviderTypeExt: optional('cryptProviderTypeExt', parseUnsignedInt),
        cryptProviderTypeExtSource: tag.attr('cryptProviderTypeExtSource'),
    };
    if (ctx.pmlNs === PRESENTATION_STRICT_NS) {
        for (const [name, value] of Object.entries(legacy)) {
            if (value !== undefined) ctx.fail(`Unexpected ${name} on Strict modifyVerifier`);
        }
    }
    return {
        algorithmName: tag.attr('algorithmName'),
        hashValue: optional('hashValue', parseBase64Binary),
        saltValue: optional('saltValue', parseBase64Binary),
        spinValue: optional('spinValue', parseUnsignedInt),
        ...legacy,
    };
}

function readPhotoAlbum(ctx: SlideContext, tag: XmlStartTag): PhotoAlbum {
    const bw = ctx.bool(tag, 'bw');
    const showCaptions = ctx.bool(tag, 'showCaptions');
    const layout = ctx.enumAttr(tag, 'layout', PHOTO_LAYOUTS);
    const frame = ctx.enumAttr(tag, 'frame', PHOTO_FRAMES);
    let extLst: PhotoAlbum['extLst'];
    ctx.sequence(
        tag,
        ['extLst'],
        (child) => {
            if (child.attr('mod') !== undefined) ctx.fail('Unexpected mod on photoAlbum/extLst');
            extLst = ctx.extensions();
        },
        { pmlOnly: true },
    );
    return { bw, showCaptions, layout, frame, extLst };
}

function readOptionalBoolAttr(
    tag: XmlStartTag,
    attrName: string,
    partPath: string,
): boolean | undefined {
    const raw = tag.attr(attrName);
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Invalid boolean ${JSON.stringify(raw)} on <presentation>/@${attrName} in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function readRequiredRId(tag: XmlStartTag, elementName: string, partPath: string): string {
    const raw = getRelTagAttr(tag, 'id');
    const trimmed = raw !== undefined ? trimXmlWs(raw) : '';
    if (trimmed.length === 0) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Missing required r:id on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

function readEntryExtLst(
    r: XmlReader,
    expectedNs: string,
    parentName: string,
    partPath: string,
): readonly UnknownExtension[] {
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        if (child.name !== 'extLst' || extLst !== undefined) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Unexpected element <${child.name}> inside <${parentName}> in ${partPath}`,
                { path: partPath },
            );
        }
        extLst = readExtLst(r, expectedNs, 'INVALID_PRESENTATION', partPath);
    });
    return extLst ?? [];
}

function assertNoPmlChildren(
    r: XmlReader,
    expectedNs: string,
    parentName: string,
    partPath: string,
): void {
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Unexpected element <${child.name}> inside <${parentName}> in ${partPath}`,
            { path: partPath },
        );
    });
}

function readSlideMasterIdLst(
    r: XmlReader,
    expectedNs: string,
    partPath: string,
): readonly SlideMasterIdEntry[] {
    const entries: SlideMasterIdEntry[] = [];
    const seenIds = new Set<number>();
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        if (child.name !== 'sldMasterId') {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Unexpected element <${child.name}> inside <sldMasterIdLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawId = child.attr('id');
        let id: number | undefined;
        if (rawId !== undefined) {
            const parsed = parseUnsignedInt(rawId);
            if (parsed === undefined || parsed < SLIDE_MASTER_ID_MIN) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Invalid sldMasterId/@id ${JSON.stringify(rawId)} in ${partPath}`,
                    { path: partPath },
                );
            }
            if (seenIds.has(parsed)) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Duplicate sldMasterId/@id ${parsed} in ${partPath}`,
                    { path: partPath },
                );
            }
            seenIds.add(parsed);
            id = parsed;
        }
        const rId = readRequiredRId(child, 'sldMasterId', partPath);
        const extLst = readEntryExtLst(r, expectedNs, 'sldMasterId', partPath);
        entries.push({ id, rId, extLst });
    });
    return entries;
}

function readSingleMasterIdLst(
    r: XmlReader,
    expectedNs: string,
    listName: 'notesMasterIdLst' | 'handoutMasterIdLst',
    entryName: 'notesMasterId' | 'handoutMasterId',
    partPath: string,
): NotesMasterIdEntry | undefined {
    let entry: NotesMasterIdEntry | undefined;
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        if (child.name !== entryName) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Unexpected element <${child.name}> inside <${listName}> in ${partPath}`,
                { path: partPath },
            );
        }
        if (entry !== undefined) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Duplicate <${entryName}> inside <${listName}> in ${partPath}`,
                { path: partPath },
            );
        }
        const rId = readRequiredRId(child, entryName, partPath);
        const extLst = readEntryExtLst(r, expectedNs, entryName, partPath);
        entry = { rId, extLst };
    });
    return entry;
}

function readSlideIdLst(
    r: XmlReader,
    expectedNs: string,
    partPath: string,
): readonly SlideIdEntry[] {
    const entries: SlideIdEntry[] = [];
    const seenIds = new Set<number>();
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        if (child.name !== 'sldId') {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Unexpected element <${child.name}> inside <sldIdLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawId = child.attr('id');
        if (rawId === undefined) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Missing required attribute "id" on <sldId> in ${partPath}`,
                { path: partPath },
            );
        }
        const id = parseSlideId(rawId);
        if (id === undefined) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Invalid sldId/@id ${JSON.stringify(rawId)} in ${partPath}`,
                { path: partPath },
            );
        }
        if (seenIds.has(id)) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Duplicate sldId/@id ${id} in ${partPath}`,
                { path: partPath },
            );
        }
        seenIds.add(id);
        const rId = readRequiredRId(child, 'sldId', partPath);
        const extLst = readEntryExtLst(r, expectedNs, 'sldId', partPath);
        entries.push({ id, rId, extLst });
    });
    return entries;
}

function readEmbeddedFonts(r: XmlReader, ns: string, path: string): readonly EmbeddedFont[] {
    const ctx = new SlideContext(r, ns, 'INVALID_PRESENTATION', path);
    const entries: EmbeddedFont[] = [];
    r.readChildren((tag) => {
        if (tag.namespace !== ns) return;
        if (tag.name !== 'embeddedFont') ctx.fail('Expected embeddedFont in embeddedFontLst');
        let font: DrawingTextFont | undefined;
        const faces: Partial<
            Record<'regular' | 'bold' | 'italic' | 'boldItalic', { readonly rId: string }>
        > = {};
        ctx.sequence(
            tag,
            ['font', 'regular', 'bold', 'italic', 'boldItalic'],
            (child) => {
                if (child.name === 'font') {
                    try {
                        font = readDrawingTextFontAttributes(child, 'INVALID_DRAWING', path);
                    } catch (error) {
                        if (error instanceof DrawingMlError)
                            throw new PptxError(ctx.code, error.message, { path, cause: error });
                        throw error;
                    }
                } else if (
                    child.name === 'regular' ||
                    child.name === 'bold' ||
                    child.name === 'italic' ||
                    child.name === 'boldItalic'
                ) {
                    faces[child.name] = {
                        rId: ctx.required(child.attr('id', ctx.relNs), `${child.name}/@r:id`),
                    };
                }
                ctx.sequence(child, [], () => {});
            },
            { required: ['font'], pmlOnly: true },
        );
        entries.push({
            font: ctx.required(font, 'embeddedFont/font'),
            regular: faces.regular,
            bold: faces.bold,
            italic: faces.italic,
            boldItalic: faces.boldItalic,
        });
    });
    return entries;
}

function readCustomShows(r: XmlReader, ns: string, path: string): readonly CustomShow[] {
    const relNs = ns === PRESENTATION_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    function fail(reason: string): never {
        throw new PptxError('INVALID_PRESENTATION', `${reason} in ${path}`, { path });
    }
    function slides() {
        const entries: CustomShowSlide[] = [];
        r.readChildren((tag) => {
            if (tag.namespace !== ns) return;
            if (tag.name !== 'sld') fail(`Unexpected <${tag.name}> in sldLst`);
            const rId = tag.attr('id', relNs);
            if (rId === undefined || !trimXmlWs(rId)) fail('Missing required r:id on <sld>');
            assertNoPmlChildren(r, ns, 'sld', path);
            entries.push({ rId });
        });
        return entries;
    }
    const shows: CustomShow[] = [];
    const ids = new Set<number>();
    const names = new Set<string>();
    r.readChildren((tag) => {
        if (tag.namespace !== ns) return;
        if (tag.name !== 'custShow') fail(`Unexpected <${tag.name}> in custShowLst`);
        const name = tag.attr('name') ?? fail('Missing custShow/@name');
        const id =
            parseUnsignedInt(tag.attr('id') ?? fail('Missing custShow/@id')) ??
            fail('Invalid custShow/@id');
        if (ids.has(id)) fail(`Duplicate custShow/@id ${id}`);
        if (names.has(name)) fail(`Duplicate custShow/@name ${JSON.stringify(name)}`);
        ids.add(id);
        names.add(name);
        let sldLst: readonly CustomShowSlide[] | undefined;
        let extLst: readonly UnknownExtension[] | undefined;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            if (child.name === 'sldLst' && sldLst === undefined) sldLst = slides();
            else if (child.name === 'extLst' && sldLst !== undefined && extLst === undefined) {
                if (child.attr('mod') !== undefined) fail('Unexpected mod on custShow/extLst');
                extLst = readExtLst(r, ns, 'INVALID_PRESENTATION', path);
            } else fail(`Unexpected <${child.name}> in custShow`);
        });
        shows.push({
            name,
            id,
            sldLst: sldLst ?? fail('Missing sldLst in custShow'),
            extLst,
        });
    });
    return shows;
}

function readSlideSize(
    r: XmlReader,
    tag: XmlStartTag,
    expectedNs: string,
    partPath: string,
    ctx: PartParseContext,
): SlideSize {
    const rawCx = tag.attr('cx');
    const rawCy = tag.attr('cy');
    if (rawCx === undefined || rawCy === undefined) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Missing required cx/cy attribute on <sldSz> in ${partPath}`,
            { path: partPath },
        );
    }
    const cx = parseSignedInt(rawCx);
    const cy = parseSignedInt(rawCy);
    if (
        cx === undefined ||
        cx < SLIDE_SIZE_MIN ||
        cx > SLIDE_SIZE_MAX ||
        cy === undefined ||
        cy < SLIDE_SIZE_MIN ||
        cy > SLIDE_SIZE_MAX
    ) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Invalid <sldSz> coordinates cx=${JSON.stringify(rawCx)} cy=${JSON.stringify(rawCy)} in ${partPath}`,
            { path: partPath },
        );
    }
    const rawType = tag.attr('type');
    let type: SlideSizeType | undefined;
    if (rawType !== undefined) {
        const trimmed = trimXmlWs(rawType);
        if (trimmed.length === 0) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Invalid sldSz/@type ${JSON.stringify(rawType)} in ${partPath}`,
                { path: partPath },
            );
        }
        if (SLIDE_SIZE_TYPES.has(trimmed)) {
            type = trimmed as SlideSizeType;
        } else {
            ctx.warn(
                'INVALID_VALUE',
                `Non-standard sldSz/@type ${JSON.stringify(rawType)} in ${partPath}`,
                { element: 'sldSz', attribute: 'type', rawValue: rawType },
            );
        }
    }
    assertNoPmlChildren(r, expectedNs, 'sldSz', partPath);
    return { cx, cy, type };
}

function readNotesSize(
    r: XmlReader,
    tag: XmlStartTag,
    expectedNs: string,
    partPath: string,
): NotesSize {
    const rawCx = tag.attr('cx');
    const rawCy = tag.attr('cy');
    if (rawCx === undefined || rawCy === undefined) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Missing required cx/cy attribute on <notesSz> in ${partPath}`,
            { path: partPath },
        );
    }
    const cx = parsePositiveCoordinate(rawCx);
    const cy = parsePositiveCoordinate(rawCy);
    if (cx === undefined || cy === undefined) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Invalid <notesSz> coordinates cx=${JSON.stringify(rawCx)} cy=${JSON.stringify(rawCy)} in ${partPath}`,
            { path: partPath },
        );
    }
    assertNoPmlChildren(r, expectedNs, 'notesSz', partPath);
    return { cx, cy };
}

/**
 * 流式解析 `ppt/presentation.xml` Part，产出 1:1 忠实的 {@link PresentationPart}。
 */
export function parsePresentationPart(part: Part): PresentationPart {
    const partPath = part.path;
    const bytes = part.bytes();
    const ctx = new PartParseContext(partPath);

    let sldMasterIds: readonly SlideMasterIdEntry[] = [];
    let notesMasterId: NotesMasterIdEntry | undefined;
    let handoutMasterId: HandoutMasterIdEntry | undefined;
    let sldIds: readonly SlideIdEntry[] = [];
    let sldSz: SlideSize | undefined;
    let notesSz: NotesSize | undefined;
    let smartTags: PresentationSmartTags | undefined;
    let embeddedFontLst: readonly EmbeddedFont[] | undefined;
    let photoAlbum: PhotoAlbum | undefined;
    let custDataLst: CustomerDataList | undefined;
    let custShowLst: readonly CustomShow[] | undefined;
    let kinsoku: PresentationKinsoku | undefined;
    let defaultTextStyle: DrawingTextListStyle | undefined;
    let modifyVerifier: PresentationModifyVerifier | undefined;
    let extLst: readonly PresentationExtension[] = [];

    let serverZoom: number | undefined;
    let firstSlideNum: number | undefined;
    let showSpecialPlsOnTitleSld: boolean | undefined;
    let rtl: boolean | undefined;
    let removePersonalInfoOnSave: boolean | undefined;
    let compatMode: boolean | undefined;
    let strictFirstAndLastChars: boolean | undefined;
    let embedTrueTypeFonts: boolean | undefined;
    let saveSubsetFonts: boolean | undefined;
    let autoCompressPictures: boolean | undefined;
    let bookmarkIdSeed: number | undefined;
    let conformance: PresentationConformance | undefined;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.name !== 'presentation' || !isPresentationNs(root.namespace)) {
            throw new PptxError(
                'INVALID_PRESENTATION',
                `Expected root <presentation> in PresentationML namespace in ${partPath}, got <${root.name}> (${root.namespace ?? 'no namespace'})`,
                { path: partPath },
            );
        }

        const expectedNs = root.namespace;
        const isStrict = expectedNs === PRESENTATION_STRICT_NS;

        const dmlNs = isStrict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        const rawServerZoom = root.attr('serverZoom');
        if (rawServerZoom !== undefined) {
            const parsed = parsePercentage(rawServerZoom, isStrict);
            if (parsed === undefined) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Invalid serverZoom ${JSON.stringify(rawServerZoom)} on <presentation> in ${partPath}`,
                    { path: partPath },
                );
            }
            serverZoom = parsed;
        }

        const rawFirstSlideNum = root.attr('firstSlideNum');
        if (rawFirstSlideNum !== undefined) {
            const parsed = parseSignedInt(rawFirstSlideNum);
            if (parsed === undefined) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Invalid firstSlideNum ${JSON.stringify(rawFirstSlideNum)} on <presentation> in ${partPath}`,
                    { path: partPath },
                );
            }
            firstSlideNum = parsed;
        }

        showSpecialPlsOnTitleSld = readOptionalBoolAttr(root, 'showSpecialPlsOnTitleSld', partPath);
        rtl = readOptionalBoolAttr(root, 'rtl', partPath);
        removePersonalInfoOnSave = readOptionalBoolAttr(root, 'removePersonalInfoOnSave', partPath);
        compatMode = readOptionalBoolAttr(root, 'compatMode', partPath);
        strictFirstAndLastChars = readOptionalBoolAttr(root, 'strictFirstAndLastChars', partPath);
        embedTrueTypeFonts = readOptionalBoolAttr(root, 'embedTrueTypeFonts', partPath);
        saveSubsetFonts = readOptionalBoolAttr(root, 'saveSubsetFonts', partPath);
        autoCompressPictures = readOptionalBoolAttr(root, 'autoCompressPictures', partPath);

        const rawBookmarkIdSeed = root.attr('bookmarkIdSeed');
        if (rawBookmarkIdSeed !== undefined) {
            const parsed = parseUnsignedInt(rawBookmarkIdSeed);
            if (
                parsed === undefined ||
                parsed < BOOKMARK_ID_SEED_MIN ||
                parsed > BOOKMARK_ID_SEED_MAX
            ) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Invalid bookmarkIdSeed ${JSON.stringify(rawBookmarkIdSeed)} on <presentation> in ${partPath}`,
                    { path: partPath },
                );
            }
            bookmarkIdSeed = parsed;
        }

        const rawConformance = root.attr('conformance');
        if (rawConformance !== undefined) {
            if (rawConformance !== 'strict' && rawConformance !== 'transitional') {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Invalid conformance ${JSON.stringify(rawConformance)} on <presentation> in ${partPath}`,
                    { path: partPath },
                );
            }
            conformance = rawConformance;
        }

        const slideCtx = new SlideContext(r, expectedNs, 'INVALID_PRESENTATION', partPath);
        let lastStage = 0;
        let hasNotesMasterIdLst = false;
        r.readChildren((child) => {
            if (child.namespace !== expectedNs) {
                return;
            }
            const stage = CHILD_STAGE.get(child.name);
            if (stage === undefined) {
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Unexpected element <${child.name}> inside <presentation> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (child.name === 'notesMasterIdLst') {
                if (hasNotesMasterIdLst || lastStage >= 15) {
                    throw new PptxError(
                        'INVALID_PRESENTATION',
                        `Out-of-order or duplicate <notesMasterIdLst> inside <presentation> in ${partPath}`,
                        { path: partPath },
                    );
                }
                hasNotesMasterIdLst = true;
                if (stage <= lastStage) {
                    ctx.warn(
                        'OUT_OF_ORDER_ELEMENT',
                        `Out-of-order <p:notesMasterIdLst> inside <presentation> in ${partPath}`,
                        { element: 'notesMasterIdLst' },
                    );
                } else {
                    lastStage = stage;
                }
            } else {
                if (stage <= lastStage) {
                    throw new PptxError(
                        'INVALID_PRESENTATION',
                        `Out-of-order or duplicate <${child.name}> inside <presentation> in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastStage = stage;
            }

            switch (child.name) {
                case 'sldMasterIdLst':
                    sldMasterIds = readSlideMasterIdLst(r, expectedNs, partPath);
                    break;
                case 'notesMasterIdLst':
                    notesMasterId = readSingleMasterIdLst(
                        r,
                        expectedNs,
                        'notesMasterIdLst',
                        'notesMasterId',
                        partPath,
                    );
                    break;
                case 'handoutMasterIdLst':
                    handoutMasterId = readSingleMasterIdLst(
                        r,
                        expectedNs,
                        'handoutMasterIdLst',
                        'handoutMasterId',
                        partPath,
                    );
                    break;
                case 'sldIdLst':
                    sldIds = readSlideIdLst(r, expectedNs, partPath);
                    break;
                case 'sldSz':
                    sldSz = readSlideSize(r, child, expectedNs, partPath, ctx);
                    break;
                case 'notesSz':
                    notesSz = readNotesSize(r, child, expectedNs, partPath);
                    break;
                case 'smartTags':
                    smartTags = { rId: trimXmlWs(slideCtx.relId(child)) };
                    assertNoPmlChildren(r, expectedNs, child.name, partPath);
                    break;
                case 'embeddedFontLst':
                    embeddedFontLst = readEmbeddedFonts(r, expectedNs, partPath);
                    break;
                case 'custShowLst':
                    custShowLst = readCustomShows(r, expectedNs, partPath);
                    break;
                case 'photoAlbum':
                    photoAlbum = readPhotoAlbum(slideCtx, child);
                    break;
                case 'custDataLst':
                    custDataLst = readCustomerDataList(slideCtx);
                    break;
                case 'kinsoku':
                    kinsoku = {
                        lang: child.attr('lang'),
                        invalStChars: slideCtx.required(
                            child.attr('invalStChars'),
                            'kinsoku/@invalStChars',
                        ),
                        invalEndChars: slideCtx.required(
                            child.attr('invalEndChars'),
                            'kinsoku/@invalEndChars',
                        ),
                    };
                    assertNoPmlChildren(r, expectedNs, child.name, partPath);
                    break;
                case 'defaultTextStyle':
                    defaultTextStyle = readTextListStyle(
                        r,
                        child,
                        dmlNs,
                        'INVALID_PRESENTATION',
                        partPath,
                    );
                    break;
                case 'modifyVerifier':
                    modifyVerifier = readModifyVerifier(slideCtx, child);
                    assertNoPmlChildren(r, expectedNs, child.name, partPath);
                    break;
                case 'extLst':
                    extLst = readPresentationExtensions(r, expectedNs, ctx);
                    break;
            }
        });
    });

    if (notesSz === undefined) {
        throw new PptxError(
            'INVALID_PRESENTATION',
            `Missing required <notesSz> element in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        ...createXmlPartBase(part, bytes, ctx.diagnostics()),
        sldMasterIds,
        notesMasterId,
        handoutMasterId,
        sldIds,
        sldSz,
        notesSz,
        smartTags,
        embeddedFontLst,
        custShowLst,
        photoAlbum,
        custDataLst,
        kinsoku,
        defaultTextStyle,
        modifyVerifier,
        serverZoom,
        firstSlideNum,
        showSpecialPlsOnTitleSld,
        rtl,
        removePersonalInfoOnSave,
        compatMode,
        strictFirstAndLastChars,
        embedTrueTypeFonts,
        saveSubsetFonts,
        autoCompressPictures,
        bookmarkIdSeed,
        conformance,
        extLst,
    };
}
