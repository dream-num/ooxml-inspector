import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseDecimalNumber, parseOnOff } from '../../common/xml-attr.js';
import { readParagraphProperties } from '../shared/paragraph-props.js';
import {
    type Mutable,
    type WordHost,
    oneOf,
    optional,
    readOnOff,
    readSequence,
    readWordRoot,
    required,
} from '../shared/reader.js';
import { readRunProperties } from '../shared/run-props.js';
import {
    readTableCellProperties,
    readTableProperties,
    readTableRowProperties,
} from '../shared/table-props.js';
import {
    type DocumentDefaults,
    type LatentStyles,
    type StyleDefinition,
    type StyleProperties,
    type StylesPart,
    TABLE_REGIONS,
    type TableStyleProperties,
} from './model.js';

function readDefaults(r: XmlReader, host: WordHost): DocumentDefaults {
    let rPrDefault: DocumentDefaults['rPrDefault'];
    let pPrDefault: DocumentDefaults['pPrDefault'];
    readSequence(
        r,
        host,
        'docDefaults',
        ['rPrDefault', 'pPrDefault'],
        (tag) => {
            if (tag.name === 'rPrDefault') {
                let rPr: StyleProperties['rPr'];
                readSequence(
                    r,
                    host,
                    tag.name,
                    ['rPr'],
                    () => {
                        rPr = readRunProperties(r, host);
                    },
                    { complete: true },
                );
                rPrDefault = { rPr };
            } else {
                let pPr: StyleProperties['pPr'];
                readSequence(
                    r,
                    host,
                    tag.name,
                    ['pPr'],
                    () => {
                        pPr = readParagraphProperties(r, host, 'CT_PPrGeneral');
                    },
                    { complete: true },
                );
                pPrDefault = { pPr };
            }
        },
        { complete: true },
    );
    return { rPrDefault, pPrDefault };
}

function readLatentStyles(r: XmlReader, host: WordHost, tag: XmlStartTag): LatentStyles {
    const lsdExceptions: LatentStyles['lsdExceptions'][number][] = [];
    const latentStyles = {
        count: optional(host, tag, 'count', parseDecimalNumber),
        defLockedState: optional(host, tag, 'defLockedState', parseOnOff),
        defUIPriority: optional(host, tag, 'defUIPriority', parseDecimalNumber),
        defSemiHidden: optional(host, tag, 'defSemiHidden', parseOnOff),
        defUnhideWhenUsed: optional(host, tag, 'defUnhideWhenUsed', parseOnOff),
        defQFormat: optional(host, tag, 'defQFormat', parseOnOff),
        lsdExceptions,
    };
    readSequence(
        r,
        host,
        tag.name,
        ['lsdException'],
        (child) => {
            lsdExceptions.push({
                name: required(host, child, 'name', String),
                locked: optional(host, child, 'locked', parseOnOff),
                uiPriority: optional(host, child, 'uiPriority', parseDecimalNumber),
                semiHidden: optional(host, child, 'semiHidden', parseOnOff),
                unhideWhenUsed: optional(host, child, 'unhideWhenUsed', parseOnOff),
                qFormat: optional(host, child, 'qFormat', parseOnOff),
            });
        },
        { complete: true, repeatable: ['lsdException'] },
    );
    return latentStyles;
}

const PROPERTY_ORDER = ['pPr', 'rPr', 'tblPr', 'trPr', 'tcPr'];
const STYLE_ORDER = [
    'name',
    'aliases',
    'basedOn',
    'next',
    'link',
    'autoRedefine',
    'hidden',
    'uiPriority',
    'semiHidden',
    'unhideWhenUsed',
    'qFormat',
    'locked',
    'personal',
    'personalCompose',
    'personalReply',
    'rsid',
    ...PROPERTY_ORDER,
    'tblStylePr',
];

function emptyProperties(): Mutable<StyleProperties> {
    return { pPr: undefined, rPr: undefined, tblPr: undefined, trPr: undefined, tcPr: undefined };
}

function readProperty(r: XmlReader, host: WordHost, name: string, props: Mutable<StyleProperties>) {
    switch (name) {
        case 'pPr':
            props.pPr = readParagraphProperties(r, host, 'CT_PPrGeneral');
            break;
        case 'rPr':
            props.rPr = readRunProperties(r, host);
            break;
        case 'tblPr':
            props.tblPr = readTableProperties(r, host, 'CT_TblPrBase');
            break;
        case 'trPr':
            props.trPr = readTableRowProperties(r, host);
            break;
        case 'tcPr':
            props.tcPr = readTableCellProperties(r, host);
            break;
    }
}

function readTableStyle(r: XmlReader, host: WordHost, tag: XmlStartTag): TableStyleProperties {
    const type = required(host, tag, 'type', oneOf(TABLE_REGIONS));
    const props = emptyProperties();
    readSequence(
        r,
        host,
        tag.name,
        PROPERTY_ORDER,
        (child) => {
            readProperty(r, host, child.name, props);
        },
        { complete: true },
    );
    return { type, ...props };
}

function readStyle(r: XmlReader, host: WordHost, tag: XmlStartTag): StyleDefinition {
    const tblStylePr: TableStyleProperties[] = [];
    const style: Mutable<StyleDefinition> = {
        type: optional(host, tag, 'type', oneOf(['paragraph', 'character', 'table', 'numbering'])),
        styleId: tag.attr('styleId', host.ns),
        default: optional(host, tag, 'default', parseOnOff),
        customStyle: optional(host, tag, 'customStyle', parseOnOff),
        name: undefined,
        aliases: undefined,
        basedOn: undefined,
        next: undefined,
        link: undefined,
        uiPriority: undefined,
        semiHidden: undefined,
        unhideWhenUsed: undefined,
        qFormat: undefined,
        locked: undefined,
        ...emptyProperties(),
        tblStylePr,
    };
    readSequence(
        r,
        host,
        tag.name,
        STYLE_ORDER,
        (child) => {
            const name = child.name;
            switch (name) {
                case 'name':
                case 'aliases':
                case 'basedOn':
                case 'next':
                case 'link':
                    style[name] = required(host, child, 'val', String);
                    break;
                case 'uiPriority':
                    style.uiPriority = required(host, child, 'val', parseDecimalNumber);
                    break;
                case 'semiHidden':
                case 'unhideWhenUsed':
                case 'qFormat':
                case 'locked':
                    style[name] = readOnOff(host, child);
                    break;
                case 'tblStylePr':
                    tblStylePr.push(readTableStyle(r, host, child));
                    break;
                default:
                    readProperty(r, host, name, style);
            }
        },
        { complete: true, repeatable: ['tblStylePr'] },
    );
    return style;
}

export function parseStylesPart(part: Part): StylesPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, 'styles', 'INVALID_STYLES');
        let docDefaults: DocumentDefaults | undefined;
        let latentStyles: LatentStyles | undefined;
        const styles: StyleDefinition[] = [];
        readSequence(
            r,
            host,
            'styles',
            ['docDefaults', 'latentStyles', 'style'],
            (tag) => {
                if (tag.name === 'docDefaults') docDefaults = readDefaults(r, host);
                else if (tag.name === 'latentStyles') latentStyles = readLatentStyles(r, host, tag);
                else styles.push(readStyle(r, host, tag));
            },
            { complete: true, repeatable: ['style'] },
        );
        return { ...createXmlPartBase(part, bytes, host.ctx), docDefaults, latentStyles, styles };
    });
}
