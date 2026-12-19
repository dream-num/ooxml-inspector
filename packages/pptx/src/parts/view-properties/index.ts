import {
    DrawingMlError,
    parseDrawingCoordinate32,
    parsePositiveFixedPercentage,
    readDrawingPoint2D,
    readDrawingScale2D,
    readDrawingSize2D,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PptxError } from '../../errors.js';
import type { SlideContext } from '../common-slide/context.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readSlideRoot } from '../shared/slide-root.js';
import { states, views } from './types.js';
import type {
    CommonSlideViewProperties,
    CommonViewProperties,
    NormalViewPortion,
    NormalViewProperties,
    NotesTextViewProperties,
    OutlineViewProperties,
    OutlineViewSlideEntry,
    SlideSorterViewProperties,
    SlideViewProperties,
    ViewGuide,
    ViewPropertiesPart,
} from './types.js';
export type * from './types.js';

function empty(ctx: SlideContext, tag: XmlStartTag) {
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.pmlNs || child.namespace === ctx.dmlNs)
            ctx.fail(`Unexpected <${child.name}> in <${tag.name}>`);
    });
}

function readNormal(ctx: SlideContext, tag: XmlStartTag): NormalViewProperties {
    const showOutlineIcons = ctx.bool(tag, 'showOutlineIcons');
    const snapVertSplitter = ctx.bool(tag, 'snapVertSplitter');
    const preferSingleView = ctx.bool(tag, 'preferSingleView');
    const vertBarState = ctx.enumAttr(tag, 'vertBarState', states);
    const horzBarState = ctx.enumAttr(tag, 'horzBarState', states);
    let restoredLeft: NormalViewPortion | undefined;
    let restoredTop: NormalViewPortion | undefined;
    let extLst: readonly UnknownExtension[] = [];
    ctx.sequence(
        tag,
        ['restoredLeft', 'restoredTop', 'extLst'],
        (child) => {
            if (child.name === 'extLst') {
                extLst = ctx.extensions();
                return;
            }
            const field = `${child.name}/@sz`;
            const sz = parsePositiveFixedPercentage(
                ctx.required(child.attr('sz'), field),
                ctx.dmlNs,
                field,
                'INVALID_DRAWING',
                ctx.path,
            );
            const portion = { sz, autoAdjust: ctx.bool(child, 'autoAdjust') };
            empty(ctx, child);
            if (child.name === 'restoredLeft') restoredLeft = portion;
            else restoredTop = portion;
        },
        { required: ['restoredLeft', 'restoredTop'], pmlOnly: true },
    );
    return {
        showOutlineIcons,
        snapVertSplitter,
        preferSingleView,
        vertBarState,
        horzBarState,
        restoredLeft: ctx.required(restoredLeft, 'restoredLeft'),
        restoredTop: ctx.required(restoredTop, 'restoredTop'),
        extLst,
    };
}

function readCommon(ctx: SlideContext, tag: XmlStartTag): CommonViewProperties {
    const varScale = ctx.bool(tag, 'varScale');
    let scale: CommonViewProperties['scale'] | undefined;
    let origin: CommonViewProperties['origin'] | undefined;
    const order = ['scale', 'origin'];
    ctx.sequence(
        tag,
        order,
        (child) => {
            if (child.name === 'scale')
                scale = readDrawingScale2D(ctx.r, ctx.dmlNs, 'INVALID_DRAWING', ctx.path);
            else {
                origin = readDrawingPoint2D(child, 'origin', 'INVALID_DRAWING', ctx.path);
                empty(ctx, child);
            }
        },
        { required: order, pmlOnly: true },
    );
    return {
        varScale,
        scale: ctx.required(scale, 'scale'),
        origin: ctx.required(origin, 'origin'),
    };
}

function entries<T>(ctx: SlideContext, name: string, read: (tag: XmlStartTag) => T): readonly T[] {
    const list: T[] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.pmlNs) return;
        if (child.name !== name) ctx.fail(`Expected <${name}>, got <${child.name}>`);
        list.push(read(child));
        empty(ctx, child);
    });
    return list;
}

function readSlideSettings(ctx: SlideContext, tag: XmlStartTag): CommonSlideViewProperties {
    const snapToGrid = ctx.bool(tag, 'snapToGrid');
    const snapToObjects = ctx.bool(tag, 'snapToObjects');
    const showGuides = ctx.bool(tag, 'showGuides');
    let cViewPr: CommonViewProperties | undefined;
    let guideLst: readonly ViewGuide[] | undefined;
    ctx.sequence(
        tag,
        ['cViewPr', 'guideLst'],
        (child) => {
            if (child.name === 'cViewPr') cViewPr = readCommon(ctx, child);
            else
                guideLst = entries<ViewGuide>(ctx, 'guide', (guide) => {
                    const raw = guide.attr('pos');
                    return {
                        orient: ctx.enumAttr(guide, 'orient', ['horz', 'vert']),
                        pos:
                            raw === undefined
                                ? undefined
                                : parseDrawingCoordinate32(
                                      raw,
                                      'guide/@pos',
                                      'INVALID_DRAWING',
                                      ctx.path,
                                  ),
                    };
                });
        },
        { required: ['cViewPr'], pmlOnly: true },
    );
    return {
        snapToGrid,
        snapToObjects,
        showGuides,
        cViewPr: ctx.required(cViewPr, 'cViewPr'),
        guideLst,
    };
}

function readSlideView(ctx: SlideContext, tag: XmlStartTag): SlideViewProperties {
    let cSldViewPr: CommonSlideViewProperties | undefined;
    let extLst: readonly UnknownExtension[] = [];
    ctx.sequence(
        tag,
        ['cSldViewPr', 'extLst'],
        (child) => {
            if (child.name === 'cSldViewPr') cSldViewPr = readSlideSettings(ctx, child);
            else extLst = ctx.extensions();
        },
        { required: ['cSldViewPr'], pmlOnly: true },
    );
    return { cSldViewPr: ctx.required(cSldViewPr, 'cSldViewPr'), extLst };
}

function readViewWithDirectCommonProperties(ctx: SlideContext, tag: XmlStartTag) {
    let cViewPr: CommonViewProperties | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let sldLst: readonly OutlineViewSlideEntry[] | undefined;
    const outline = tag.name === 'outlineViewPr';
    ctx.sequence(
        tag,
        outline ? ['cViewPr', 'sldLst', 'extLst'] : ['cViewPr', 'extLst'],
        (child) => {
            if (child.name === 'cViewPr') cViewPr = readCommon(ctx, child);
            else if (child.name === 'sldLst')
                sldLst = entries(ctx, 'sld', (sld) => ({
                    rId: ctx.required(sld.attr('id', ctx.relNs), 'sld/@r:id'),
                    collapse: ctx.bool(sld, 'collapse'),
                }));
            else extLst = ctx.extensions();
        },
        { required: ['cViewPr'], pmlOnly: true },
    );
    const common = { cViewPr: ctx.required(cViewPr, 'cViewPr'), extLst };
    return { common, sldLst };
}

export function parseViewPropertiesPart(part: Part): ViewPropertiesPart {
    try {
        return readSlideRoot(part, 'viewPr', (ctx, root) => {
            const lastView = ctx.enumAttr(root, 'lastView', views);
            const showComments = ctx.bool(root, 'showComments');
            let normalViewPr: NormalViewProperties | undefined;
            let slideViewPr: SlideViewProperties | undefined;
            let outlineViewPr: OutlineViewProperties | undefined;
            let notesTextViewPr: NotesTextViewProperties | undefined;
            let sorterViewPr: SlideSorterViewProperties | undefined;
            let notesViewPr: SlideViewProperties | undefined;
            let gridSpacing: ViewPropertiesPart['gridSpacing'];
            let extLst: readonly UnknownExtension[] = [];
            ctx.sequence(
                root,
                [
                    'normalViewPr',
                    'slideViewPr',
                    'outlineViewPr',
                    'notesTextViewPr',
                    'sorterViewPr',
                    'notesViewPr',
                    'gridSpacing',
                    'extLst',
                ],
                (child) => {
                    switch (child.name) {
                        case 'normalViewPr':
                            normalViewPr = readNormal(ctx, child);
                            break;
                        case 'slideViewPr':
                            slideViewPr = readSlideView(ctx, child);
                            break;
                        case 'outlineViewPr': {
                            const { common, sldLst } = readViewWithDirectCommonProperties(
                                ctx,
                                child,
                            );
                            outlineViewPr = { ...common, sldLst };
                            break;
                        }
                        case 'notesTextViewPr':
                            notesTextViewPr = readViewWithDirectCommonProperties(ctx, child).common;
                            break;
                        case 'sorterViewPr':
                            sorterViewPr = {
                                showFormatting: ctx.bool(child, 'showFormatting'),
                                ...readViewWithDirectCommonProperties(ctx, child).common,
                            };
                            break;
                        case 'notesViewPr':
                            notesViewPr = readSlideView(ctx, child);
                            break;
                        case 'gridSpacing':
                            gridSpacing = readDrawingSize2D(
                                child,
                                'gridSpacing',
                                'INVALID_DRAWING',
                                ctx.path,
                            );
                            empty(ctx, child);
                            break;
                        case 'extLst':
                            extLst = ctx.extensions();
                            break;
                    }
                },
                { pmlOnly: true },
            );
            return {
                lastView,
                showComments,
                normalViewPr,
                slideViewPr,
                outlineViewPr,
                notesTextViewPr,
                sorterViewPr,
                notesViewPr,
                gridSpacing,
                extLst,
            };
        });
    } catch (cause) {
        if (!(cause instanceof DrawingMlError)) throw cause;
        throw new PptxError('INVALID_VIEW_PROPERTIES', cause.message, { path: part.path, cause });
    }
}
