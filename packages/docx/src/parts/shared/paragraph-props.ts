import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    parseDecimalNumber,
    parseEighthPointMeasure,
    parseHexColor,
    parseOnOff,
    parseSignedTwipsMeasure,
    parseTwipsMeasure,
    parseUnsignedDecimalNumber,
} from '../../common/xml-attr.js';
import { type Shading, readShading } from './color.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readOnOff,
    readSequence,
    required,
} from './reader.js';
import { type RunProperties, readRunProperties } from './run-props.js';

const ALIGNMENTS = [
    'start',
    'center',
    'end',
    'both',
    'mediumKashida',
    'distribute',
    'numTab',
    'highKashida',
    'lowKashida',
    'thaiDistribute',
    'left',
    'right',
] as const;
const TAB_ALIGNMENTS = [
    'clear',
    'start',
    'center',
    'end',
    'decimal',
    'bar',
    'num',
    'left',
    'right',
] as const;
const TAB_LEADERS = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const;
const BORDERS = [
    'nil',
    'none',
    'single',
    'thick',
    'double',
    'dotted',
    'dashed',
    'dotDash',
    'dotDotDash',
    'triple',
    'thinThickSmallGap',
    'thickThinSmallGap',
    'thinThickThinSmallGap',
    'thinThickMediumGap',
    'thickThinMediumGap',
    'thinThickThinMediumGap',
    'thinThickLargeGap',
    'thickThinLargeGap',
    'thinThickThinLargeGap',
    'wave',
    'doubleWave',
    'dashSmallGap',
    'dashDotStroked',
    'threeDEmboss',
    'threeDEngrave',
    'outset',
    'inset',
    'apples',
    'archedScallops',
    'babyPacifier',
    'babyRattle',
    'balloons3Colors',
    'balloonsHotAir',
    'basicBlackDashes',
    'basicBlackDots',
    'basicBlackSquares',
    'basicThinLines',
    'basicWhiteDashes',
    'basicWhiteDots',
    'basicWhiteSquares',
    'basicWideInline',
    'basicWideMidline',
    'basicWideOutline',
    'bats',
    'birds',
    'birdsFlight',
    'cabins',
    'cakeSlice',
    'candyCorn',
    'celticKnotwork',
    'certificateBanner',
    'chainLink',
    'champagneBottle',
    'checkedBarBlack',
    'checkedBarColor',
    'checkered',
    'christmasTree',
    'circlesLines',
    'circlesRectangles',
    'classicalWave',
    'clocks',
    'compass',
    'confetti',
    'confettiGrays',
    'confettiOutline',
    'confettiStreamers',
    'confettiWhite',
    'cornerTriangles',
    'couponCutoutDashes',
    'couponCutoutDots',
    'crazyMaze',
    'creaturesButterfly',
    'creaturesFish',
    'creaturesInsects',
    'creaturesLadyBug',
    'crossStitch',
    'cup',
    'decoArch',
    'decoArchColor',
    'decoBlocks',
    'diamondsGray',
    'doubleD',
    'doubleDiamonds',
    'earth1',
    'earth2',
    'earth3',
    'eclipsingSquares1',
    'eclipsingSquares2',
    'eggsBlack',
    'fans',
    'film',
    'firecrackers',
    'flowersBlockPrint',
    'flowersDaisies',
    'flowersModern1',
    'flowersModern2',
    'flowersPansy',
    'flowersRedRose',
    'flowersRoses',
    'flowersTeacup',
    'flowersTiny',
    'gems',
    'gingerbreadMan',
    'gradient',
    'handmade1',
    'handmade2',
    'heartBalloon',
    'heartGray',
    'hearts',
    'heebieJeebies',
    'holly',
    'houseFunky',
    'hypnotic',
    'iceCreamCones',
    'lightBulb',
    'lightning1',
    'lightning2',
    'mapPins',
    'mapleLeaf',
    'mapleMuffins',
    'marquee',
    'marqueeToothed',
    'moons',
    'mosaic',
    'musicNotes',
    'northwest',
    'ovals',
    'packages',
    'palmsBlack',
    'palmsColor',
    'paperClips',
    'papyrus',
    'partyFavor',
    'partyGlass',
    'pencils',
    'people',
    'peopleWaving',
    'peopleHats',
    'poinsettias',
    'postageStamp',
    'pumpkin1',
    'pushPinNote2',
    'pushPinNote1',
    'pyramids',
    'pyramidsAbove',
    'quadrants',
    'rings',
    'safari',
    'sawtooth',
    'sawtoothGray',
    'scaredCat',
    'seattle',
    'shadowedSquares',
    'sharksTeeth',
    'shorebirdTracks',
    'skyrocket',
    'snowflakeFancy',
    'snowflakes',
    'sombrero',
    'southwest',
    'stars',
    'starsTop',
    'stars3d',
    'starsBlack',
    'starsShadowed',
    'sun',
    'swirligig',
    'tornPaper',
    'tornPaperBlack',
    'trees',
    'triangleParty',
    'triangles',
    'triangle1',
    'triangle2',
    'triangleCircle1',
    'triangleCircle2',
    'shapes1',
    'shapes2',
    'twistedLines1',
    'twistedLines2',
    'vine',
    'waveline',
    'weavingAngles',
    'weavingBraid',
    'weavingRibbon',
    'weavingStrips',
    'whiteFlowers',
    'woodwork',
    'xIllusions',
    'zanyTriangles',
    'zigZag',
    'zigZagStitch',
    'custom',
] as const;
const SIDES = ['top', 'left', 'bottom', 'right', 'between', 'bar'] as const;

interface Border {
    readonly val: (typeof BORDERS)[number];
    /** 线型边框宽度以八分之一磅计。 */
    readonly sz: number | string | undefined;
    /** 边框间距以磅计。 */
    readonly space: number | string | undefined;
    readonly color: string | undefined;
}

interface TabStop {
    readonly val: (typeof TAB_ALIGNMENTS)[number];
    readonly pos: number | string;
    readonly leader: (typeof TAB_LEADERS)[number] | undefined;
}

/**
 * 段落的局部声明。保留编号引用、制表位顺序和段落标记属性，不解析样式。
 * @public
 */
export interface ParagraphProperties {
    readonly pStyle: string | undefined;
    readonly keepNext: boolean | undefined;
    readonly keepLines: boolean | undefined;
    readonly pageBreakBefore: boolean | undefined;
    readonly widowControl: boolean | undefined;
    readonly numPr:
        | {
              readonly ilvl: number | string | undefined;
              readonly numId: number | string | undefined;
          }
        | undefined;
    readonly suppressLineNumbers: boolean | undefined;
    readonly pBdr: { readonly [K in (typeof SIDES)[number]]: Border | undefined } | undefined;
    readonly shd: Shading | undefined;
    readonly tabs: readonly TabStop[] | undefined;
    readonly spacing:
        | {
              readonly before: number | string | undefined;
              readonly after: number | string | undefined;
              /** 保留原始数值，单位取决于 lineRule。 */
              readonly line: number | string | undefined;
              readonly lineRule: 'auto' | 'atLeast' | 'exact' | undefined;
              readonly beforeAutospacing: boolean | undefined;
              readonly afterAutospacing: boolean | undefined;
          }
        | undefined;
    readonly ind:
        | {
              readonly left: number | string | undefined;
              readonly right: number | string | undefined;
              readonly start: number | string | undefined;
              readonly end: number | string | undefined;
              readonly hanging: number | string | undefined;
              readonly firstLine: number | string | undefined;
          }
        | undefined;
    readonly jc: (typeof ALIGNMENTS)[number] | undefined;
    readonly outlineLvl: number | string | undefined;
    /** 段落标记的属性。 */
    readonly rPr: RunProperties | undefined;
}

function readNumbering(r: XmlReader, host: WordHost) {
    let ilvl: number | string | undefined;
    let numId: number | string | undefined;
    readSequence(r, host, 'numPr', ['ilvl', 'numId', 'numberingChange', 'ins'], (tag) => {
        if (tag.name === 'ilvl') ilvl = required(host, tag, 'val', parseDecimalNumber);
        if (tag.name === 'numId') numId = required(host, tag, 'val', parseDecimalNumber);
        if (tag.name === 'numberingChange' && host.isStrict)
            invalid(host, 'Unexpected <w:numberingChange> in Strict <w:numPr>');
    });
    return { ilvl, numId };
}

function readBorders(r: XmlReader, host: WordHost) {
    const borders: Record<(typeof SIDES)[number], Border | undefined> = {
        top: undefined,
        left: undefined,
        bottom: undefined,
        right: undefined,
        between: undefined,
        bar: undefined,
    };
    readSequence(r, host, 'pBdr', SIDES, (tag) => {
        borders[tag.name as keyof typeof borders] = {
            val: required(host, tag, 'val', oneOf(BORDERS)),
            sz: optional(host, tag, 'sz', parseEighthPointMeasure),
            space: optional(host, tag, 'space', parseUnsignedDecimalNumber),
            color: optional(host, tag, 'color', parseHexColor),
        };
    });
    return borders;
}

// Transitional 额外允许物理方向 left / right。
function alignment<T extends string>(values: readonly T[]) {
    const parse = oneOf(values);
    return (raw: string, isStrict: boolean) =>
        isStrict && (raw === 'left' || raw === 'right') ? undefined : parse(raw, isStrict);
}

function readTabs(r: XmlReader, host: WordHost): readonly TabStop[] {
    const tabs: TabStop[] = [];
    let hasAlternateContent = false;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) {
            if (
                tag.namespace === 'http://schemas.openxmlformats.org/markup-compatibility/2006' &&
                tag.name === 'AlternateContent'
            ) {
                hasAlternateContent = true;
            }
            return;
        }
        if (tag.name !== 'tab') invalid(host, `Unexpected <w:${tag.name}> in <w:tabs>`);
        tabs.push({
            val: required(host, tag, 'val', alignment(TAB_ALIGNMENTS)),
            pos: required(host, tag, 'pos', parseSignedTwipsMeasure),
            leader: optional(host, tag, 'leader', oneOf(TAB_LEADERS)),
        });
    });
    if (!tabs.length && !hasAlternateContent) invalid(host, 'Missing <w:tab> in <w:tabs>');
    return tabs;
}

function readIndentation(host: WordHost, tag: XmlStartTag) {
    if (
        host.isStrict &&
        (tag.attr('left', host.ns) !== undefined || tag.attr('right', host.ns) !== undefined)
    ) {
        invalid(host, 'Unexpected w:left or w:right on Strict <w:ind>');
    }
    return {
        left: optional(host, tag, 'left', parseSignedTwipsMeasure),
        right: optional(host, tag, 'right', parseSignedTwipsMeasure),
        start: optional(host, tag, 'start', parseSignedTwipsMeasure),
        end: optional(host, tag, 'end', parseSignedTwipsMeasure),
        hanging: optional(host, tag, 'hanging', parseTwipsMeasure),
        firstLine: optional(host, tag, 'firstLine', parseTwipsMeasure),
    };
}

const ORDER = [
    'pStyle',
    'keepNext',
    'keepLines',
    'pageBreakBefore',
    'framePr',
    'widowControl',
    'numPr',
    'suppressLineNumbers',
    'pBdr',
    'shd',
    'tabs',
    'suppressAutoHyphens',
    'kinsoku',
    'wordWrap',
    'overflowPunct',
    'topLinePunct',
    'autoSpaceDE',
    'autoSpaceDN',
    'bidi',
    'adjustRightInd',
    'snapToGrid',
    'spacing',
    'ind',
    'contextualSpacing',
    'mirrorIndents',
    'suppressOverlap',
    'jc',
    'textDirection',
    'textAlignment',
    'textboxTightWrap',
    'outlineLvl',
    'divId',
    'cnfStyle',
    'rPr',
    'sectPr',
    'pPrChange',
];

export function readParagraphProperties(r: XmlReader, host: WordHost): ParagraphProperties {
    const props: Mutable<ParagraphProperties> = {
        pStyle: undefined,
        keepNext: undefined,
        keepLines: undefined,
        pageBreakBefore: undefined,
        widowControl: undefined,
        numPr: undefined,
        suppressLineNumbers: undefined,
        pBdr: undefined,
        shd: undefined,
        tabs: undefined,
        spacing: undefined,
        ind: undefined,
        jc: undefined,
        outlineLvl: undefined,
        rPr: undefined,
    };
    readSequence(r, host, 'pPr', ORDER, (tag) => {
        const name = tag.name;
        switch (name) {
            case 'pStyle':
                props.pStyle = required(host, tag, 'val', String);
                break;
            case 'keepNext':
            case 'keepLines':
            case 'pageBreakBefore':
            case 'widowControl':
            case 'suppressLineNumbers':
                props[name] = readOnOff(host, tag);
                break;
            case 'numPr':
                props.numPr = readNumbering(r, host);
                break;
            case 'pBdr':
                props.pBdr = readBorders(r, host);
                break;
            case 'shd':
                props.shd = readShading(host, tag);
                break;
            case 'tabs':
                props.tabs = readTabs(r, host);
                break;
            case 'spacing':
                props.spacing = {
                    before: optional(host, tag, 'before', parseTwipsMeasure),
                    after: optional(host, tag, 'after', parseTwipsMeasure),
                    line: optional(host, tag, 'line', parseSignedTwipsMeasure),
                    lineRule: optional(host, tag, 'lineRule', oneOf(['auto', 'exact', 'atLeast'])),
                    beforeAutospacing: optional(host, tag, 'beforeAutospacing', parseOnOff),
                    afterAutospacing: optional(host, tag, 'afterAutospacing', parseOnOff),
                };
                break;
            case 'ind':
                props.ind = readIndentation(host, tag);
                break;
            case 'jc':
                props.jc = required(host, tag, 'val', alignment(ALIGNMENTS));
                break;
            case 'outlineLvl':
                props.outlineLvl = required(host, tag, 'val', parseDecimalNumber);
                break;
            case 'rPr':
                props.rPr = readRunProperties(r, host);
                break;
        }
    });
    return props;
}
