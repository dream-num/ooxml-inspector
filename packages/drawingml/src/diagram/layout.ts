import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import type { DrawingExtension } from '../common/ext-lst.js';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    createDrawingMlPartBase,
} from '../common/namespace.js';
import { DiagramContext } from './context.js';
import { readDataModel } from './data.js';
import { readDefinition } from './definitions.js';
import { conditionValue, double, iterator } from './layout-attributes.js';
import { layoutExtensions, shapeExtensions } from './layout-extensions.js';
import type {
    DiagramAlgorithm,
    DiagramCondition,
    DiagramLayoutEntry,
    DiagramLayoutNode,
    DiagramLayoutPart,
    DiagramLayoutShape,
    DiagramSampleData,
} from './layout-types.js';
import {
    algorithmTypes,
    boolOperators,
    childOrderTypes,
    constraintRelationships,
    constraintTypes,
    elementTypes,
    functionOperators,
    functionTypes,
    parameterIds,
    shapeTypes,
    variableTypes,
} from './layout-values.js';
import { readLayoutVariables } from './properties.js';

const MAX_DEPTH = 32;

function readAlgorithm(ctx: DiagramContext, tag: XmlStartTag): DiagramAlgorithm {
    const type = ctx.required(ctx.token(tag, 'type', algorithmTypes), 'alg/@type');
    const rev = tag.attr('rev') === undefined ? undefined : ctx.uint(tag, 'rev');
    const param: DiagramAlgorithm['param'][number][] = [];
    let extLst: DiagramAlgorithm['extLst'];
    ctx.sequence(
        ['param', 'extLst'],
        (child) => {
            if (child.name === 'extLst') {
                extLst = ctx.extensions();
                return;
            }
            param.push({
                type: ctx.required(ctx.token(child, 'type', parameterIds), 'param/@type'),
                val: ctx.required(child.attr('val'), 'param/@val'),
            });
            ctx.empty();
        },
        ['param'],
    );
    return { kind: 'alg', type, rev, param, extLst };
}

function readShape(ctx: DiagramContext, tag: XmlStartTag): DiagramLayoutShape {
    const attrs = {
        type: ctx.token(tag, 'type', shapeTypes),
        rot: double(ctx, tag, 'rot'),
        blip: tag.attr('blip', ctx.strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS),
        zOrderOff: ctx.int(tag, 'zOrderOff'),
        hideGeom: ctx.bool(tag, 'hideGeom'),
        lkTxEntry: ctx.bool(tag, 'lkTxEntry'),
        blipPhldr: ctx.bool(tag, 'blipPhldr'),
    };
    let adjLst: DiagramLayoutShape['adjLst'];
    let extLst: DiagramLayoutShape['extLst'];
    ctx.sequence(['adjLst', 'extLst'], (child) => {
        if (child.name === 'extLst') {
            extLst = shapeExtensions(ctx);
            return;
        }
        adjLst = ctx.readList('adj', (adj) => {
            const idx = ctx.uint(adj, 'idx');
            if (idx === 0) ctx.fail('Expected positive adj/@idx');
            const val = ctx.required(double(ctx, adj, 'val'), 'adj/@val');
            ctx.empty();
            return { idx, val };
        });
    });
    return { kind: 'shape', ...attrs, adjLst, extLst };
}

function extensions(ctx: DiagramContext) {
    let result: readonly DrawingExtension[] | undefined;
    ctx.sequence(['extLst'], () => {
        result = ctx.extensions();
    });
    return result;
}

function constraintAttrs(ctx: DiagramContext, tag: XmlStartTag) {
    return {
        type: ctx.required(ctx.token(tag, 'type', constraintTypes), `${tag.name}/@type`),
        for: ctx.token(tag, 'for', constraintRelationships),
        forName: tag.attr('forName'),
        ptType: ctx.token(tag, 'ptType', elementTypes),
        val: double(ctx, tag, 'val'),
        fact: double(ctx, tag, 'fact'),
    };
}

function readChoose(
    ctx: DiagramContext,
    tag: XmlStartTag,
    depth: number,
): Extract<DiagramLayoutEntry, { kind: 'choose' }> {
    const name = tag.attr('name');
    const conditions: DiagramCondition[] = [];
    let otherwise: Extract<DiagramLayoutEntry, { kind: 'choose' }>['else'];
    ctx.sequence(
        ['if', 'else'],
        (branch) => {
            if (branch.name === 'else') {
                otherwise = { name: branch.attr('name'), children: children(ctx, depth, false) };
                return;
            }
            conditions.push({
                name: branch.attr('name'),
                ...iterator(ctx, branch),
                func: ctx.required(ctx.token(branch, 'func', functionTypes), 'if/@func'),
                arg: ctx.token(branch, 'arg', variableTypes),
                op: ctx.required(ctx.token(branch, 'op', functionOperators), 'if/@op'),
                val: conditionValue(ctx, branch),
                children: children(ctx, depth, false),
            });
        },
        ['if'],
    );
    if (!conditions.length) ctx.fail('Missing <dgm:if> in <dgm:choose>');
    return { kind: 'choose', name, if: conditions, else: otherwise };
}

function readEntry(ctx: DiagramContext, tag: XmlStartTag, depth: number): DiagramLayoutEntry {
    switch (tag.name) {
        case 'alg':
            return readAlgorithm(ctx, tag);
        case 'shape':
            return readShape(ctx, tag);
        case 'presOf':
            return { kind: 'presOf', ...iterator(ctx, tag), extLst: extensions(ctx) };
        case 'constrLst':
            return {
                kind: 'constrLst',
                constr: ctx.readList('constr', (child) => ({
                    ...constraintAttrs(ctx, child),
                    refType: ctx.token(child, 'refType', constraintTypes),
                    refFor: ctx.token(child, 'refFor', constraintRelationships),
                    refForName: child.attr('refForName'),
                    refPtType: ctx.token(child, 'refPtType', elementTypes),
                    op: ctx.token(child, 'op', boolOperators),
                    extLst: extensions(ctx),
                })),
            };
        case 'ruleLst':
            return {
                kind: 'ruleLst',
                rule: ctx.readList('rule', (child) => ({
                    ...constraintAttrs(ctx, child),
                    max: double(ctx, child, 'max'),
                    extLst: extensions(ctx),
                })),
            };
        case 'forEach':
            return {
                kind: 'forEach',
                name: tag.attr('name'),
                ref: tag.attr('ref'),
                ...iterator(ctx, tag),
                children: children(ctx, depth + 1, false),
            };
        case 'choose':
            return readChoose(ctx, tag, depth + 1);
        case 'layoutNode':
            return readNode(ctx, tag, depth + 1);
        case 'extLst':
            return { kind: 'extLst', extLst: ctx.extensions() };
        default:
            return ctx.fail(`Unexpected layout element <dgm:${tag.name}>`);
    }
}

function children(ctx: DiagramContext, depth: number, node: false): readonly DiagramLayoutEntry[];
function children(ctx: DiagramContext, depth: number, node: true): DiagramLayoutNode['children'];
function children(
    ctx: DiagramContext,
    depth: number,
    node: boolean,
): DiagramLayoutNode['children'] {
    if (depth > MAX_DEPTH) ctx.fail(`Layout nesting exceeds ${MAX_DEPTH}`);
    const items: DiagramLayoutNode['children'][number][] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.main) ctx.fail(`Unexpected layout element <a:${child.name}>`);
        if (child.namespace !== ctx.ns) return;
        if (node && child.name === 'varLst')
            items.push({ kind: 'varLst', ...readLayoutVariables(ctx) });
        else items.push(readEntry(ctx, child, depth));
    });
    return items;
}

function readNode(ctx: DiagramContext, tag: XmlStartTag, depth: number): DiagramLayoutNode {
    return {
        kind: 'layoutNode',
        name: tag.attr('name'),
        styleLbl: tag.attr('styleLbl'),
        chOrder: ctx.token(tag, 'chOrder', childOrderTypes),
        moveWith: tag.attr('moveWith'),
        children: children(ctx, depth, true),
    };
}

function sample(ctx: DiagramContext, tag: XmlStartTag): DiagramSampleData {
    const useDef = ctx.bool(tag, 'useDef');
    let dataModel: DiagramSampleData['dataModel'];
    ctx.sequence(['dataModel'], () => {
        dataModel = readDataModel(ctx);
    });
    return { useDef, dataModel };
}

/** 读取图示布局定义，保留各条件分支和迭代声明，不执行布局。 @public */
export function parseDiagramLayoutPart(part: Part): DiagramLayoutPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ctx = new DiagramContext(r, part.path, root, 'layoutDef');
        const defStyle = root.attr('defStyle');
        let sampData: DiagramSampleData | undefined;
        let styleData: DiagramSampleData | undefined;
        let clrData: DiagramSampleData | undefined;
        let layoutNode: DiagramLayoutNode | undefined;
        const fields = readDefinition(
            ctx,
            root,
            ['sampData', 'styleData', 'clrData', 'layoutNode'],
            (child) => {
                switch (child.name) {
                    case 'sampData':
                        sampData = sample(ctx, child);
                        break;
                    case 'styleData':
                        styleData = sample(ctx, child);
                        break;
                    case 'clrData':
                        clrData = sample(ctx, child);
                        break;
                    case 'layoutNode':
                        layoutNode = readNode(ctx, child, 1);
                        break;
                }
            },
            layoutExtensions,
        );
        return {
            ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()),
            ...fields,
            defStyle,
            sampData,
            styleData,
            clrData,
            layoutNode: ctx.required(layoutNode, '<dgm:layoutNode>'),
        };
    });
}
