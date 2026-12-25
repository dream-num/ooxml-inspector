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
    'compat',
];

/** 仅检查 xsd:base64Binary 词法，不解码。 */
function parseBase64(raw: string): string | undefined {
    const compact = raw.replace(/[ \t\r\n]+/g, '');
    const pattern =
        /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;
    return pattern.test(compact) ? raw : undefined;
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
            compat,
        };
    });
}
