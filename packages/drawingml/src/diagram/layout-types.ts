import type { DrawingExtension } from '../common/ext-lst.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import type { DiagramDataModel } from './data.js';
import type { DefinitionFields } from './definitions.js';
import type { DiagramLayoutExtension, DiagramLayoutShapeExtension } from './layout-extensions.js';
import type {
    algorithmTypes,
    axisTypes,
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
import type { DiagramLayoutVariables } from './properties.js';

/** 图示布局中的 xsd:double，特殊值保留 XML 词法。 @public */
export type DiagramDouble = number | 'NaN' | 'INF' | '-INF';

interface IteratorAttributes {
    readonly axis: readonly (typeof axisTypes)[number][] | undefined;
    readonly ptType: readonly (typeof elementTypes)[number][] | undefined;
    readonly hideLastTrans: readonly boolean[] | undefined;
    readonly st: readonly number[] | undefined;
    readonly cnt: readonly number[] | undefined;
    readonly step: readonly number[] | undefined;
}

interface ConstraintAttributes {
    readonly type: (typeof constraintTypes)[number];
    readonly for: (typeof constraintRelationships)[number] | undefined;
    readonly forName: string | undefined;
    readonly ptType: (typeof elementTypes)[number] | undefined;
    readonly val: DiagramDouble | undefined;
    readonly fact: DiagramDouble | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 布局约束，保留目标与参考对象的声明。 @public */
export interface DiagramConstraint extends ConstraintAttributes {
    readonly refType: (typeof constraintTypes)[number] | undefined;
    readonly refFor: (typeof constraintRelationships)[number] | undefined;
    readonly refForName: string | undefined;
    readonly refPtType: (typeof elementTypes)[number] | undefined;
    readonly op: (typeof boolOperators)[number] | undefined;
}

/** 布局数值规则。 @public */
export interface DiagramRule extends ConstraintAttributes {
    readonly max: DiagramDouble | undefined;
}

/** 图示算法与参数。参数值联合类型含任意字符串，按原文保留。 @public */
export interface DiagramAlgorithm {
    readonly kind: 'alg';
    readonly type: (typeof algorithmTypes)[number];
    readonly rev: number | undefined;
    readonly param: readonly {
        readonly type: (typeof parameterIds)[number];
        readonly val: string;
    }[];
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 输出形状及其调整值。 @public */
export interface DiagramLayoutShape {
    readonly kind: 'shape';
    readonly type: (typeof shapeTypes)[number] | undefined;
    readonly rot: DiagramDouble | undefined;
    readonly blip: string | undefined;
    readonly zOrderOff: number | undefined;
    readonly hideGeom: boolean | undefined;
    readonly lkTxEntry: boolean | undefined;
    readonly blipPhldr: boolean | undefined;
    readonly adjLst: readonly { readonly idx: number; readonly val: DiagramDouble }[] | undefined;
    readonly extLst: readonly (DrawingExtension | DiagramLayoutShapeExtension)[] | undefined;
}

/** 图示布局节点的有序内容。仅 layoutNode 允许包含 varLst。 @public */
export type DiagramLayoutEntry =
    | DiagramAlgorithm
    | DiagramLayoutShape
    | DiagramLayoutNode
    | (IteratorAttributes & {
          readonly kind: 'presOf';
          readonly extLst: readonly DrawingExtension[] | undefined;
      })
    | (IteratorAttributes & {
          readonly kind: 'forEach';
          readonly name: string | undefined;
          readonly ref: string | undefined;
          readonly children: readonly DiagramLayoutEntry[];
      })
    | { readonly kind: 'constrLst'; readonly constr: readonly DiagramConstraint[] }
    | { readonly kind: 'ruleLst'; readonly rule: readonly DiagramRule[] }
    | {
          readonly kind: 'choose';
          readonly name: string | undefined;
          readonly if: readonly DiagramCondition[];
          readonly else:
              | {
                    readonly name: string | undefined;
                    readonly children: readonly DiagramLayoutEntry[];
                }
              | undefined;
      }
    | { readonly kind: 'extLst'; readonly extLst: readonly DrawingExtension[] };

/** 图示条件分支，val 在整数与布尔词法重叠时也保留原始 token。 @public */
export interface DiagramCondition extends IteratorAttributes {
    readonly name: string | undefined;
    readonly func: (typeof functionTypes)[number];
    readonly arg: (typeof variableTypes)[number] | undefined;
    readonly op: (typeof functionOperators)[number];
    readonly val: string;
    readonly children: readonly DiagramLayoutEntry[];
}

/** 图示布局节点，按原顺序保留可重复的布局指令。 @public */
export interface DiagramLayoutNode {
    readonly kind: 'layoutNode';
    readonly name: string | undefined;
    readonly styleLbl: string | undefined;
    readonly chOrder: (typeof childOrderTypes)[number] | undefined;
    readonly moveWith: string | undefined;
    readonly children: readonly (
        | DiagramLayoutEntry
        | ({ readonly kind: 'varLst' } & DiagramLayoutVariables)
    )[];
}

/** 布局中的示例数据，区分空容器与省略。 @public */
export interface DiagramSampleData {
    readonly useDef: boolean | undefined;
    readonly dataModel: DiagramDataModel | undefined;
}

/** 图示布局定义（dgm:layoutDef）。 @public */
export interface DiagramLayoutPart
    extends DrawingMlPartModel,
        DefinitionFields<DiagramLayoutExtension> {
    readonly defStyle: string | undefined;
    readonly sampData: DiagramSampleData | undefined;
    readonly styleData: DiagramSampleData | undefined;
    readonly clrData: DiagramSampleData | undefined;
    readonly layoutNode: DiagramLayoutNode;
}
