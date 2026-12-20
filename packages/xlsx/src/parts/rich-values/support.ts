import type { Part } from '@ooxml-inspector/opc';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { type Dxf, readDxf } from '../styles/dxfs.js';
import { RICH_TYPES, RICH_WEB, type RichReader, readPart } from './reader.js';
import type {
    RichStylesPart,
    RichValueArray,
    RichValueArrayPart,
    RichValueWebImage,
    RichValueWebImagePart,
    SupportingPropertyBag,
    SupportingPropertyBagArray,
    SupportingPropertyBagDataPart,
    SupportingPropertyBagStructurePart,
} from './support-model.js';

const arrayTypes = ['d', 'i', 'b', 'e', 's', 'r', 'a'] as const;
const bagTypes = ['d', 'i', 'b', 's', 'spb'] as const;
const keyTypes = [...bagTypes, 'spba'] as const;
const formatTypes = ['b', 'n', 'i', 's'] as const;

function valueType<T extends string>(ctx: RichReader, tag: XmlStartTag, types: readonly T[]) {
    const raw = tag.attr('t');
    if (raw === undefined) return;
    return types.find((t) => t === raw) ?? ctx.fail(`Invalid t on <${tag.name}>`);
}

function values<T extends string>(ctx: RichReader, tag: XmlStartTag, types: readonly T[]) {
    const v: { t: T | undefined; value: string }[] = [];
    const hasAlternate = ctx.children(tag, (child) => {
        if (child.name !== 'v') ctx.unexpected(tag, child);
        v.push({ t: valueType(ctx, child, types), value: decodeXstring(ctx.text(child)) });
    });
    if (!v.length && !hasAlternate) ctx.fail('Missing <v> in <a>');
    return { v, hasAlternate };
}

export function parseRichValueArrayPart(part: Part): RichValueArrayPart {
    return readPart(part, RICH_TYPES, 'arrayData', 'INVALID_RICH_VALUE_ARRAY', (ctx, root) => {
        const count = ctx.uint(root, 'count');
        const a: RichValueArray[] = [];
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name !== 'a') ctx.unexpected(root, tag);
            const r = ctx.uint(tag, 'r');
            const c = tag.attr('c') === undefined ? undefined : ctx.uint(tag, 'c');
            const { v, hasAlternate } = values(ctx, tag, arrayTypes);
            // 维度决定单个数组的结构，不根据声明大小预分配。
            const size = r * (c ?? 1);
            if (size === 0 || v.length > size || (!hasAlternate && v.length !== size))
                ctx.fail('Rich array dimensions do not match its values');
            a.push({ r, c, v });
        });
        return { count, a, extLst };
    });
}

export function parseSupportingPropertyBagStructurePart(
    part: Part,
): SupportingPropertyBagStructurePart {
    return readPart(
        part,
        RICH_TYPES,
        'spbStructures',
        'INVALID_SUPPORTING_PROPERTY_BAG_STRUCTURE',
        (ctx, root) => {
            const count = ctx.uint(root, 'count');
            const s: SupportingPropertyBagStructurePart['s'][number][] = [];
            const extLst = ctx.withExtensions(root, (tag) => {
                if (tag.name !== 's') ctx.unexpected(root, tag);
                const names = new Set<string>();
                const k = ctx.list(tag, 'k', (key) => {
                    const n = decodeXstring(ctx.required(key, 'n'));
                    if (names.has(n))
                        ctx.fail('Duplicate key in supporting property bag structure');
                    names.add(n);
                    const t = valueType(ctx, key, keyTypes);
                    ctx.leaf(key);
                    return { n, t };
                });
                s.push({ k });
            });
            return { count, s, extLst };
        },
    );
}

function bagArrays(ctx: RichReader, tag: XmlStartTag) {
    const count = ctx.uint(tag, 'count');
    const a: SupportingPropertyBagArray[] = [];
    const extLst = ctx.withExtensions(tag, (child) => {
        if (child.name !== 'a') ctx.unexpected(tag, child);
        a.push({ count: ctx.uint(child, 'count'), v: values(ctx, child, bagTypes).v });
    });
    return { count, a, extLst };
}

function bagData(ctx: RichReader, tag: XmlStartTag) {
    const count = ctx.uint(tag, 'count');
    const spb: SupportingPropertyBag[] = [];
    const extLst = ctx.withExtensions(tag, (child) => {
        if (child.name !== 'spb') ctx.unexpected(tag, child);
        const s = ctx.uint(child, 's');
        const v = ctx.list(child, 'v', (item) => decodeXstring(ctx.text(item)));
        spb.push({ s, v });
    });
    return { count, spb, extLst };
}

export function parseSupportingPropertyBagDataPart(part: Part): SupportingPropertyBagDataPart {
    return readPart(
        part,
        RICH_TYPES,
        'supportingPropertyBags',
        'INVALID_SUPPORTING_PROPERTY_BAG_DATA',
        (ctx, root) => {
            let spbArrays: SupportingPropertyBagDataPart['spbArrays'];
            let spbData: SupportingPropertyBagDataPart['spbData'];
            const hasAlternate = ctx.children(root, (tag) => {
                if (tag.name === 'spbArrays' && !spbArrays && !spbData)
                    spbArrays = bagArrays(ctx, tag);
                else if (tag.name === 'spbData' && !spbData) spbData = bagData(ctx, tag);
                else ctx.unexpected(root, tag);
            });
            if (!spbData && !hasAlternate) ctx.fail('Missing <spbData>');
            return { spbArrays, spbData };
        },
    );
}

// 仅约束样式读取器实际遍历的元素，未知扩展和 MCE 分支的内容由原读取器整体保留或跳过。
function dxfReader(r: XmlReader, ns: string | undefined, path: string): XmlReader {
    return {
        readChildren(visit) {
            r.readChildren((child) => {
                if (isSpreadsheetNs(child.namespace) && child.namespace !== ns)
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Mixed SpreadsheetML namespaces in ${path}`,
                        { path },
                    );
                visit(child);
            });
        },
        readRoot: () => r.readRoot(),
        readText: () => r.readText(),
        readSimpleText: () => r.readSimpleText(),
        collectText: () => r.collectText(),
        readNode: () => r.readNode(),
        skipElement: () => r.skipElement(),
    };
}

function dxfs(ctx: RichReader, tag: XmlStartTag) {
    const count = tag.attr('count') === undefined ? undefined : ctx.uint(tag, 'count');
    const dxf: Dxf[] = [];
    const path = ctx.path;
    let reader: XmlReader | undefined;
    ctx.r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            if (child.namespace === RICH_TYPES) ctx.unexpected(tag, child);
            return;
        }
        if (child.name !== 'dxf') ctx.unexpected(tag, child);
        ctx.spreadsheetNamespace(child.namespace);
        try {
            reader ??= dxfReader(ctx.r, child.namespace, path);
            dxf.push(readDxf(reader, path, 'richStyles', child.namespace));
        } catch (cause) {
            if (!(cause instanceof XlsxError) || cause.code !== 'INVALID_STYLES') throw cause;
            throw new XlsxError('INVALID_RICH_STYLES', `Invalid rich style dxf: ${cause.message}`, {
                path,
                cause,
            });
        }
    });
    return { count, dxf };
}

export function parseRichStylesPart(part: Part): RichStylesPart {
    return readPart(part, RICH_TYPES, 'richStyleSheet', 'INVALID_RICH_STYLES', (ctx, root) => {
        let formats: RichStylesPart['dxfs'];
        let richProperties: RichStylesPart['richProperties'] | undefined;
        let richStyles: RichStylesPart['richStyles'] | undefined;
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name === 'dxfs' && !formats && !richProperties && !richStyles)
                formats = dxfs(ctx, tag);
            else if (tag.name === 'richProperties' && !richProperties && !richStyles) {
                richProperties = ctx.list(tag, 'rPr', (item) => {
                    const n = decodeXstring(ctx.required(item, 'n'));
                    const t = valueType(ctx, item, formatTypes) ?? ctx.fail('Missing t on <rPr>');
                    ctx.leaf(item);
                    return { n, t };
                });
            } else if (tag.name === 'richStyles' && !richStyles) {
                richStyles = ctx.list(tag, 'rSty', (item) => ({
                    dxfid: item.attr('dxfid') === undefined ? undefined : ctx.uint(item, 'dxfid'),
                    rpv: ctx.list(
                        item,
                        'rpv',
                        (p) => ({ i: ctx.uint(p, 'i'), value: ctx.text(p) }),
                        true,
                    ),
                }));
            } else ctx.unexpected(root, tag);
        });
        return {
            dxfs: formats,
            richProperties: richProperties ?? [],
            richStyles: richStyles ?? [],
            extLst,
        };
    });
}

export function parseRichValueWebImagePart(part: Part): RichValueWebImagePart {
    return readPart(part, RICH_WEB, 'webImagesSrd', 'INVALID_RICH_VALUE_WEB_IMAGE', (ctx, root) => {
        const webImageSrd: RichValueWebImage[] = [];
        let relNs: string | undefined;
        function relation(tag: XmlStartTag) {
            const id = tag.attr('id', OFFICE_REL_NS);
            const strict = tag.attr('id', OFFICE_REL_STRICT_NS);
            const ns = id === undefined ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
            if ((id !== undefined && strict !== undefined) || (relNs !== undefined && relNs !== ns))
                ctx.fail('Mixed relationship namespaces');
            relNs = ns;
            const rId = id ?? strict ?? ctx.fail(`Missing r:id on <${tag.name}>`);
            ctx.leaf(tag);
            return { rId };
        }
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name !== 'webImageSrd') ctx.unexpected(root, tag);
            let address: RichValueWebImage['address'];
            let moreImagesAddress: RichValueWebImage['moreImagesAddress'];
            let blip: RichValueWebImage['blip'];
            const hasAlternate = ctx.children(tag, (child) => {
                if (child.name === 'address' && !address && !moreImagesAddress && !blip)
                    address = relation(child);
                else if (child.name === 'moreImagesAddress' && !moreImagesAddress && !blip)
                    moreImagesAddress = relation(child);
                else if (child.name === 'blip' && !blip) blip = relation(child);
                else ctx.unexpected(tag, child);
            });
            if (!address && !hasAlternate) ctx.fail('Missing <address> in <webImageSrd>');
            webImageSrd.push({ address, moreImagesAddress, blip });
        });
        return { webImageSrd, extLst };
    });
}
