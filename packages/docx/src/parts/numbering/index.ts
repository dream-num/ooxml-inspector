import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseDecimalNumber, parseLongHex, parseOnOff } from '../../common/xml-attr.js';
import { NUMBER_FORMATS } from '../shared/number-format.js';
import { parseJustification, readParagraphProperties } from '../shared/paragraph-props.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    isAlternateContent,
    oneOf,
    optional,
    readOnOff,
    readSequence,
    readWordRoot,
    required,
} from '../shared/reader.js';
import { readRunProperties } from '../shared/run-props.js';
import type {
    AbstractNum,
    LevelOverride,
    NumberingInstance,
    NumberingLevel,
    NumberingPart,
} from './model.js';

const LEVEL_ORDER = [
    'start',
    'numFmt',
    'lvlRestart',
    'pStyle',
    'isLgl',
    'suff',
    'lvlText',
    'lvlPicBulletId',
    'legacy',
    'lvlJc',
    'pPr',
    'rPr',
];
const ABSTRACT_ORDER = [
    'nsid',
    'multiLevelType',
    'tmpl',
    'name',
    'styleLink',
    'numStyleLink',
    'lvl',
];
const NUMBERING_ORDER = ['numPicBullet', 'abstractNum', 'num', 'numIdMacAtCleanup'];

function readPictureBullet(r: XmlReader, host: WordHost, tag: XmlStartTag) {
    const numPicBulletId = required(host, tag, 'numPicBulletId', parseDecimalNumber);
    let hasPayload = false;
    let hasAlternateContent = false;
    r.readChildren((child) => {
        if (child.namespace !== host.ns) {
            if (isAlternateContent(child)) hasAlternateContent = true;
            return;
        }
        if (hasPayload || (child.name !== 'drawing' && (host.isStrict || child.name !== 'pict')))
            invalid(host, `Unexpected <w:${child.name}> in <w:numPicBullet>`);
        hasPayload = true;
    });
    if (!hasPayload && !hasAlternateContent) invalid(host, 'Missing picture in <w:numPicBullet>');
    return { numPicBulletId };
}

function readLevel(r: XmlReader, host: WordHost, tag: XmlStartTag): NumberingLevel {
    const level: Mutable<NumberingLevel> = {
        ilvl: required(host, tag, 'ilvl', parseDecimalNumber),
        tplc: optional(host, tag, 'tplc', parseLongHex),
        tentative: optional(host, tag, 'tentative', parseOnOff),
        start: undefined,
        numFmt: undefined,
        format: undefined,
        lvlRestart: undefined,
        pStyle: undefined,
        isLgl: undefined,
        suff: undefined,
        lvlText: undefined,
        lvlPicBulletId: undefined,
        lvlJc: undefined,
        pPr: undefined,
        rPr: undefined,
    };
    readSequence(
        r,
        host,
        tag.name,
        LEVEL_ORDER,
        (child) => {
            const name = child.name;
            switch (name) {
                case 'start':
                case 'lvlRestart':
                case 'lvlPicBulletId':
                    level[name] = required(host, child, 'val', parseDecimalNumber);
                    break;
                case 'numFmt':
                    level.numFmt = required(host, child, 'val', oneOf(NUMBER_FORMATS));
                    level.format = child.attr('format', host.ns);
                    break;
                case 'pStyle':
                    level.pStyle = required(host, child, 'val', String);
                    break;
                case 'isLgl':
                    level.isLgl = readOnOff(host, child);
                    break;
                case 'suff':
                    level.suff = required(host, child, 'val', oneOf(['tab', 'space', 'nothing']));
                    break;
                case 'lvlText':
                    level.lvlText = {
                        val: child.attr('val', host.ns),
                        isNull: optional(host, child, 'null', parseOnOff),
                    };
                    break;
                case 'legacy':
                    if (host.isStrict) invalid(host, 'Unexpected <w:legacy> in Strict <w:lvl>');
                    break;
                case 'lvlJc':
                    level.lvlJc = required(host, child, 'val', parseJustification);
                    break;
                case 'pPr':
                    level.pPr = readParagraphProperties(r, host, 'CT_PPrGeneral');
                    break;
                case 'rPr':
                    level.rPr = readRunProperties(r, host);
                    break;
            }
        },
        { complete: true },
    );
    return level;
}

function readAbstractNum(r: XmlReader, host: WordHost, tag: XmlStartTag): AbstractNum {
    const levels: NumberingLevel[] = [];
    const definition: Mutable<AbstractNum> = {
        abstractNumId: required(host, tag, 'abstractNumId', parseDecimalNumber),
        nsid: undefined,
        multiLevelType: undefined,
        tmpl: undefined,
        name: undefined,
        styleLink: undefined,
        numStyleLink: undefined,
        levels,
    };
    readSequence(
        r,
        host,
        tag.name,
        ABSTRACT_ORDER,
        (child) => {
            const name = child.name;
            switch (name) {
                case 'nsid':
                case 'tmpl':
                    definition[name] = required(host, child, 'val', parseLongHex);
                    break;
                case 'multiLevelType':
                    definition.multiLevelType = required(
                        host,
                        child,
                        'val',
                        oneOf(['singleLevel', 'multilevel', 'hybridMultilevel']),
                    );
                    break;
                case 'name':
                case 'styleLink':
                case 'numStyleLink':
                    definition[name] = required(host, child, 'val', String);
                    break;
                case 'lvl':
                    if (levels.length >= 9) invalid(host, 'Too many <w:lvl> in <w:abstractNum>');
                    levels.push(readLevel(r, host, child));
                    break;
            }
        },
        { complete: true, repeatable: ['lvl'] },
    );
    return definition;
}

function readOverride(r: XmlReader, host: WordHost, tag: XmlStartTag): LevelOverride {
    const ilvl = required(host, tag, 'ilvl', parseDecimalNumber);
    let startOverride: number | string | undefined;
    let lvl: NumberingLevel | undefined;
    readSequence(
        r,
        host,
        tag.name,
        ['startOverride', 'lvl'],
        (child) => {
            if (child.name === 'startOverride')
                startOverride = required(host, child, 'val', parseDecimalNumber);
            else lvl = readLevel(r, host, child);
        },
        { complete: true },
    );
    return { ilvl, startOverride, lvl };
}

function readInstance(r: XmlReader, host: WordHost, tag: XmlStartTag): NumberingInstance {
    const numId = host.isStrict
        ? required(host, tag, 'numId', parseDecimalNumber)
        : optional(host, tag, 'numId', parseDecimalNumber);
    if (numId === undefined) {
        host.ctx.warn('MISSING_REQUIRED_ATTRIBUTE', 'Missing w:numId on <w:num>', {
            element: 'num',
            attribute: 'numId',
        });
    }
    let abstractNumId: number | string | undefined;
    const levelOverrides: LevelOverride[] = [];
    readSequence(
        r,
        host,
        tag.name,
        ['abstractNumId', 'lvlOverride'],
        (child) => {
            if (child.name === 'abstractNumId') {
                abstractNumId = required(host, child, 'val', parseDecimalNumber);
            } else {
                if (abstractNumId === undefined)
                    invalid(host, 'Expected <w:abstractNumId> before <w:lvlOverride>');
                if (levelOverrides.length >= 9)
                    invalid(host, 'Too many <w:lvlOverride> in <w:num>');
                levelOverrides.push(readOverride(r, host, child));
            }
        },
        { complete: true, repeatable: ['lvlOverride'] },
    );
    if (abstractNumId === undefined) invalid(host, 'Missing <w:abstractNumId> in <w:num>');
    return { numId, abstractNumId, levelOverrides };
}

export function parseNumberingPart(part: Part): NumberingPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, 'numbering', 'INVALID_NUMBERING');
        const numPicBullets: NumberingPart['numPicBullets'][number][] = [];
        const abstractNums: AbstractNum[] = [];
        const instances: NumberingInstance[] = [];
        let numIdMacAtCleanup: number | string | undefined;
        readSequence(
            r,
            host,
            'numbering',
            NUMBERING_ORDER,
            (tag) => {
                switch (tag.name) {
                    case 'numPicBullet':
                        numPicBullets.push(readPictureBullet(r, host, tag));
                        break;
                    case 'abstractNum':
                        abstractNums.push(readAbstractNum(r, host, tag));
                        break;
                    case 'num':
                        instances.push(readInstance(r, host, tag));
                        break;
                    case 'numIdMacAtCleanup':
                        numIdMacAtCleanup = required(host, tag, 'val', parseDecimalNumber);
                        break;
                }
            },
            { complete: true, repeatable: ['numPicBullet', 'abstractNum', 'num'] },
        );
        return {
            ...createXmlPartBase(part, bytes, host.ctx),
            numPicBullets,
            abstractNums,
            instances,
            numIdMacAtCleanup,
        };
    });
}
