import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import {
    parseDecimalNumber,
    parseDecimalNumberOrPercent,
    parseLongHex,
    parseOnOff,
    parseTwipsMeasure,
} from '../../common/xml-attr.js';
import { readEndnoteProperties, readFootnoteProperties } from '../shared/note-props.js';
import {
    type WordHost,
    invalid,
    oneOf,
    optional,
    readOnOff,
    readSequence,
    readWordRoot,
    required,
} from '../shared/reader.js';
import type { CompatSetting, DocumentProtection, SettingsPart } from './model.js';

const SETTINGS_ORDER = [
    'zoom',
    'trackRevisions',
    'documentProtection',
    'defaultTabStop',
    'evenAndOddHeaders',
    'updateFields',
    'hdrShapeDefaults',
    'footnotePr',
    'endnotePr',
    'compat',
];

const BASE64_PAD2_SECOND = 'AQgw';
const BASE64_PAD1_THIRD = 'AEIMQUYcgkosw048';

function isBase64DataChar(code: number): boolean {
    return (
        (code >= 65 && code <= 90) || // A-Z
        (code >= 97 && code <= 122) || // a-z
        (code >= 48 && code <= 57) || // 0-9
        code === 43 || // +
        code === 47 // /
    );
}

/** 线性扫描检查 xsd:base64Binary 词法，避免大属性触发正则栈溢出，保留原始字符串。 */
function parseBase64(raw: string): string | undefined {
    let count = 0;
    let pad = 0;
    let lastDataChar = '';
    for (let i = 0; i < raw.length; i++) {
        const code = raw.charCodeAt(i);
        if (code === 32 || code === 9 || code === 10 || code === 13) continue;
        if (code === 61) {
            pad++;
            if (pad > 2) return undefined;
            continue;
        }
        if (pad > 0 || !isBase64DataChar(code)) return undefined;
        count++;
        lastDataChar = raw.charAt(i);
    }
    const total = count + pad;
    if (total === 0) return raw;
    if (total % 4 !== 0) return undefined;
    if (pad === 2) {
        if (count < 2 || !BASE64_PAD2_SECOND.includes(lastDataChar)) return undefined;
    } else if (pad === 1) {
        if (count < 3 || !BASE64_PAD1_THIRD.includes(lastDataChar)) return undefined;
    }
    return raw;
}

function readProtection(host: WordHost, tag: XmlStartTag): DocumentProtection {
    const transitional = {
        cryptProviderType: optional(
            host,
            tag,
            'cryptProviderType',
            oneOf(['rsaAES', 'rsaFull', 'custom']),
        ),
        cryptAlgorithmClass: optional(host, tag, 'cryptAlgorithmClass', oneOf(['hash', 'custom'])),
        cryptAlgorithmType: optional(host, tag, 'cryptAlgorithmType', oneOf(['typeAny', 'custom'])),
        cryptAlgorithmSid: optional(host, tag, 'cryptAlgorithmSid', parseDecimalNumber),
        cryptSpinCount: optional(host, tag, 'cryptSpinCount', parseDecimalNumber),
        cryptProvider: tag.attr('cryptProvider', host.ns),
        algIdExt: optional(host, tag, 'algIdExt', parseLongHex),
        algIdExtSource: tag.attr('algIdExtSource', host.ns),
        cryptProviderTypeExt: optional(host, tag, 'cryptProviderTypeExt', parseLongHex),
        cryptProviderTypeExtSource: tag.attr('cryptProviderTypeExtSource', host.ns),
        hash: optional(host, tag, 'hash', parseBase64),
        salt: optional(host, tag, 'salt', parseBase64),
    };
    if (host.isStrict) {
        for (const [name, value] of Object.entries(transitional)) {
            if (value !== undefined)
                invalid(host, `Unexpected w:${name} on Strict <w:documentProtection>`);
        }
    }
    return {
        edit: optional(
            host,
            tag,
            'edit',
            oneOf(['none', 'readOnly', 'comments', 'trackedChanges', 'forms']),
        ),
        formatting: optional(host, tag, 'formatting', parseOnOff),
        enforcement: optional(host, tag, 'enforcement', parseOnOff),
        algorithmName: tag.attr('algorithmName', host.ns),
        hashValue: optional(host, tag, 'hashValue', parseBase64),
        saltValue: optional(host, tag, 'saltValue', parseBase64),
        spinCount: optional(host, tag, 'spinCount', parseDecimalNumber),
        ...transitional,
    };
}

function readCompat(r: XmlReader, host: WordHost) {
    const compatSettings: CompatSetting[] = [];
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns || tag.name !== 'compatSetting') return;
        compatSettings.push({
            name: tag.attr('name', host.ns),
            uri: tag.attr('uri', host.ns),
            val: tag.attr('val', host.ns),
        });
    });
    return { compatSettings };
}

export function parseSettingsPart(part: Part): SettingsPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, 'settings', 'INVALID_SETTINGS');
        let zoom: SettingsPart['zoom'];
        let trackRevisions: boolean | undefined;
        let documentProtection: DocumentProtection | undefined;
        let defaultTabStop: number | string | undefined;
        let evenAndOddHeaders: boolean | undefined;
        let footnotePr: SettingsPart['footnotePr'];
        let endnotePr: SettingsPart['endnotePr'];
        let compat: SettingsPart['compat'];
        readSequence(r, host, 'settings', SETTINGS_ORDER, (tag) => {
            switch (tag.name) {
                case 'zoom':
                    zoom = {
                        val: optional(
                            host,
                            tag,
                            'val',
                            oneOf(['none', 'fullPage', 'bestFit', 'textFit']),
                        ),
                        percent: optional(host, tag, 'percent', parseDecimalNumberOrPercent),
                    };
                    break;
                case 'trackRevisions':
                    trackRevisions = readOnOff(host, tag);
                    break;
                case 'documentProtection':
                    documentProtection = readProtection(host, tag);
                    break;
                case 'defaultTabStop':
                    defaultTabStop = required(host, tag, 'val', parseTwipsMeasure);
                    break;
                case 'evenAndOddHeaders':
                    evenAndOddHeaders = readOnOff(host, tag);
                    break;
                case 'hdrShapeDefaults':
                    if (host.isStrict)
                        invalid(host, 'Unexpected <w:hdrShapeDefaults> in Strict <w:settings>');
                    break;
                case 'footnotePr':
                    footnotePr = readFootnoteProperties(r, host, 'settings');
                    break;
                case 'endnotePr':
                    endnotePr = readEndnoteProperties(r, host, 'settings');
                    break;
                case 'compat':
                    compat = readCompat(r, host);
                    break;
            }
        });
        return {
            ...createXmlPartBase(part, bytes, host.ctx),
            zoom,
            trackRevisions,
            documentProtection,
            defaultTabStop,
            evenAndOddHeaders,
            ...(footnotePr !== undefined && { footnotePr }),
            ...(endnotePr !== undefined && { endnotePr }),
            compat,
        };
    });
}
