import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlPartModel } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import {
    parseGuid,
    parseLongHex,
    parseOnOff,
    parseUcharHex,
    trimXmlWs,
} from '../../common/xml-attr.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readEmpty,
    readOnOff,
    readSequence,
    readWordRoot,
    required,
} from '../shared/reader.js';

/** 字体表中的嵌入声明，rId 相对于字体表，不读取字体数据。 @public */
export interface EmbeddedFont {
    readonly rId: string;
    readonly fontKey: string | undefined;
    readonly subsetted: boolean | undefined;
}

/** 字体的 Unicode 子范围和代码页位图，保留十六进制字面量。 @public */
export interface FontSignature {
    readonly usb0: string;
    readonly usb1: string;
    readonly usb2: string;
    readonly usb3: string;
    readonly csb0: string;
    readonly csb1: string;
}

/** w:font 的单条声明。 @public */
export interface FontEntry {
    readonly name: string;
    readonly altName?: string;
    readonly panose1?: string;
    readonly charset?: {
        readonly val: string | undefined;
        readonly characterSet: string | undefined;
    };
    readonly family?: 'decorative' | 'modern' | 'roman' | 'script' | 'swiss' | 'auto';
    readonly notTrueType?: boolean;
    readonly pitch?: 'fixed' | 'variable' | 'default';
    readonly sig?: FontSignature;
    readonly embedRegular?: EmbeddedFont;
    readonly embedBold?: EmbeddedFont;
    readonly embedItalic?: EmbeddedFont;
    readonly embedBoldItalic?: EmbeddedFont;
}

/** 主文档字体表，按声明顺序保留同名字体。 @public */
export interface FontTablePart extends XmlPartModel {
    readonly fonts: readonly FontEntry[];
}

const order = [
    'altName',
    'panose1',
    'charset',
    'family',
    'notTrueType',
    'pitch',
    'sig',
    'embedRegular',
    'embedBold',
    'embedItalic',
    'embedBoldItalic',
];

function readFont(r: XmlReader, host: WordHost, tag: XmlStartTag): FontEntry {
    const font: Mutable<FontEntry> = { name: required(host, tag, 'name', String) };
    readSequence(
        r,
        host,
        'font',
        order,
        (child) => {
            switch (child.name) {
                case 'altName':
                    font.altName = required(host, child, 'val', String);
                    break;
                case 'panose1':
                    font.panose1 = required(host, child, 'val', (raw) => {
                        const value = trimXmlWs(raw);
                        return /^[0-9A-Fa-f]{20}$/.test(value) ? value : undefined;
                    });
                    break;
                case 'charset': {
                    const val = optional(host, child, 'val', parseUcharHex);
                    if (host.isStrict && val !== undefined)
                        invalid(host, 'Unexpected w:val on Strict <w:charset>');
                    font.charset = { val, characterSet: child.attr('characterSet', host.ns) };
                    break;
                }
                case 'family':
                    font.family = required(
                        host,
                        child,
                        'val',
                        oneOf(['decorative', 'modern', 'roman', 'script', 'swiss', 'auto']),
                    );
                    break;
                case 'notTrueType':
                    font.notTrueType = readOnOff(host, child);
                    break;
                case 'pitch':
                    font.pitch = required(
                        host,
                        child,
                        'val',
                        oneOf(['fixed', 'variable', 'default']),
                    );
                    break;
                case 'sig':
                    font.sig = {
                        usb0: required(host, child, 'usb0', parseLongHex),
                        usb1: required(host, child, 'usb1', parseLongHex),
                        usb2: required(host, child, 'usb2', parseLongHex),
                        usb3: required(host, child, 'usb3', parseLongHex),
                        csb0: required(host, child, 'csb0', parseLongHex),
                        csb1: required(host, child, 'csb1', parseLongHex),
                    };
                    break;
                case 'embedRegular':
                case 'embedBold':
                case 'embedItalic':
                case 'embedBoldItalic': {
                    const rId = child.attr('id', host.relNs);
                    if (rId === undefined) invalid(host, `Missing r:id on <w:${child.name}>`);
                    font[child.name] = {
                        rId,
                        fontKey: optional(host, child, 'fontKey', parseGuid),
                        subsetted: optional(host, child, 'subsetted', parseOnOff),
                    };
                    break;
                }
            }
            readEmpty(r, host, child.name);
        },
        { complete: true },
    );
    return font;
}

export function parseFontTablePart(part: Part): FontTablePart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, 'fonts', 'INVALID_FONT_TABLE');
        const fonts: FontEntry[] = [];
        readSequence(r, host, 'fonts', ['font'], (tag) => fonts.push(readFont(r, host, tag)), {
            complete: true,
            repeatable: ['font'],
        });
        return { ...createXmlPartBase(part, bytes, host.ctx), fonts };
    });
}
