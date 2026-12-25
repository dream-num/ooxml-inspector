import type { Part } from '@ooxml-inspector/opc';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { getRelTagAttr } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import type {
    RichValue,
    RichValueDataPart,
    RichValueGlobalType,
    RichValueKey,
    RichValueRelsPart,
    RichValueStructure,
    RichValueStructurePart,
    RichValueTypesPart,
} from './model.js';
import { RICH_DATA, RICH_RELS, RICH_TYPES, type RichReader, readPart } from './reader.js';

function value(ctx: RichReader, tag: XmlStartTag): RichValue {
    const s = ctx.uint(tag, 's');
    let fb: RichValue['fb'];
    const v: string[] = [];
    ctx.children(tag, (child) => {
        if (child.name === 'fb' && !fb && !v.length) {
            const t = child.attr('t');
            if (t !== undefined && t !== 'b' && t !== 'n' && t !== 'e' && t !== 's')
                return ctx.fail('Invalid t on <fb>');
            fb = { t, value: ctx.text(child) };
        } else if (child.name === 'v') v.push(decodeXstring(ctx.text(child)));
        else ctx.unexpected(tag, child);
    });
    if (!v.length) ctx.fail('Missing <v> in <rv>');
    return { s, fb, v };
}

export function parseRichValueDataPart(part: Part): RichValueDataPart {
    return readPart(part, RICH_DATA, 'rvData', 'INVALID_RICH_VALUE_DATA', (ctx, root) => {
        const count = ctx.uint(root, 'count');
        const rv: RichValue[] = [];
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name !== 'rv') ctx.unexpected(root, tag);
            rv.push(value(ctx, tag));
        });
        return { count, rv, extLst };
    });
}

const keyTypes = ['d', 'i', 'b', 'e', 's', 'r', 'a', 'spb'] as const;
function structure(ctx: RichReader, tag: XmlStartTag): RichValueStructure {
    const t = ctx.required(tag, 't');
    const names = new Set<string>();
    const k = ctx.list<RichValueKey>(tag, 'k', (child) => {
        const n = decodeXstring(ctx.required(child, 'n'));
        const key = n.toLowerCase();
        if (names.has(key)) ctx.fail('Duplicate key in <s>');
        names.add(key);
        const type = child.attr('t');
        const kind = keyTypes.find((v) => v === type);
        if (type !== undefined && kind === undefined) ctx.fail('Invalid t on <k>');
        ctx.leaf(child);
        return { n, t: kind };
    });
    return { t, k };
}

export function parseRichValueStructurePart(part: Part): RichValueStructurePart {
    return readPart(
        part,
        RICH_DATA,
        'rvStructures',
        'INVALID_RICH_VALUE_STRUCTURE',
        (ctx, root) => {
            const count = ctx.uint(root, 'count');
            const s: RichValueStructure[] = [];
            const extLst = ctx.withExtensions(root, (tag) => {
                if (tag.name !== 's') ctx.unexpected(root, tag);
                s.push(structure(ctx, tag));
            });
            return { count, s, extLst };
        },
    );
}

function typeInfo(ctx: RichReader, tag: XmlStartTag): RichValueGlobalType {
    let keyFlags: RichValueGlobalType['keyFlags'] | undefined;
    const extLst = ctx.withExtensions(tag, (child) => {
        if (child.name !== 'keyFlags' || keyFlags) ctx.unexpected(tag, child);
        keyFlags = ctx.list(child, 'key', (key) => ({
            name: ctx.required(key, 'name'),
            flag: ctx.list(key, 'flag', (item) => {
                const name = ctx.required(item, 'name');
                const value = ctx.boolean(item, 'value');
                ctx.leaf(item);
                return { name, value };
            }),
        }));
    });
    return { keyFlags: keyFlags ?? [], extLst };
}

export function parseRichValueTypesPart(part: Part): RichValueTypesPart {
    return readPart(part, RICH_TYPES, 'rvTypesInfo', 'INVALID_RICH_VALUE_TYPES', (ctx, root) => {
        let global: RichValueTypesPart['global'];
        let types: RichValueTypesPart['types'];
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name === 'global' && !global && !types) global = typeInfo(ctx, tag);
            else if (tag.name === 'types' && !types)
                types = ctx.list(
                    tag,
                    'type',
                    (child) => ({
                        name: ctx.required(child, 'name'),
                        ...typeInfo(ctx, child),
                    }),
                    true,
                );
            else ctx.unexpected(root, tag);
        });
        return { global, types, extLst };
    });
}

export function parseRichValueRelsPart(part: Part): RichValueRelsPart {
    return readPart(part, RICH_RELS, 'richValueRels', 'INVALID_RICH_VALUE_RELS', (ctx, root) => {
        const rel: { rId: string }[] = [];
        const extLst = ctx.withExtensions(root, (tag) => {
            if (tag.name !== 'rel') ctx.unexpected(root, tag);
            const rId = getRelTagAttr(tag, 'id');
            if (rId === undefined) return ctx.fail('Missing r:id on <rel>');
            rel.push({ rId });
            ctx.leaf(tag);
        });
        return { rel, extLst };
    });
}
