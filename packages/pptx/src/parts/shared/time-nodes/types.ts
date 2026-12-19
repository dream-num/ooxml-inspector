import type { SlideTimeCondition, SlideTimeIteration } from './conditions.js';
import type { SlideTimeTarget } from './target.js';
import type { SlideAnimationKeyframe, SlideAnimationValue } from './variant.js';

export const nodeTypes = [
    'clickEffect',
    'withEffect',
    'afterEffect',
    'mainSeq',
    'interactiveSeq',
    'clickPar',
    'withGroup',
    'afterGroup',
    'tmRoot',
] as const;
export const presets = ['entr', 'exit', 'emph', 'path', 'verb', 'mediacall'] as const;
export const behaviorTypes = [
    'anim',
    'animClr',
    'animEffect',
    'animMotion',
    'animRot',
    'animScale',
    'cmd',
    'set',
] as const;

/** p:cTn。时长为毫秒，重复次数为千分之一次，百分比为千分之一百分点。 @public */
export interface SlideCommonTimeNode {
    readonly id: number | undefined;
    readonly presetID: number | undefined;
    readonly presetClass: (typeof presets)[number] | undefined;
    readonly presetSubtype: number | undefined;
    readonly dur: number | 'indefinite' | undefined;
    /** 2500 表示 2.5 次。 */
    readonly repeatCount: number | 'indefinite' | undefined;
    readonly repeatDur: number | 'indefinite' | undefined;
    readonly spd: number | undefined;
    readonly accel: number | undefined;
    readonly decel: number | undefined;
    readonly autoRev: boolean | undefined;
    readonly restart: 'always' | 'whenNotActive' | 'never' | undefined;
    readonly fill: 'remove' | 'freeze' | 'hold' | 'transition' | undefined;
    readonly syncBehavior: 'canSlip' | 'locked' | undefined;
    readonly tmFilter: string | undefined;
    readonly evtFilter: string | undefined;
    readonly display: boolean | undefined;
    readonly masterRel: 'sameClick' | 'lastClick' | 'nextClick' | undefined;
    readonly bldLvl: number | undefined;
    readonly grpId: number | undefined;
    readonly afterEffect: boolean | undefined;
    readonly nodeType: (typeof nodeTypes)[number] | undefined;
    readonly nodePh: boolean | undefined;
    readonly stCondLst: readonly SlideTimeCondition[] | undefined;
    readonly endCondLst: readonly SlideTimeCondition[] | undefined;
    readonly endSync: SlideTimeCondition | undefined;
    readonly iterate: SlideTimeIteration | undefined;
    readonly childTnLst: readonly SlideTimeNode[] | undefined;
    readonly subTnLst: readonly SlideTimeNode[] | undefined;
}

/** p:cBhvr 通用动画行为，保留属性名及字符串表达。 @public */
export interface SlideCommonBehavior {
    readonly cTn: SlideCommonTimeNode;
    readonly tgtEl: SlideTimeTarget;
    readonly attrNameLst: readonly string[] | undefined;
    readonly additive: 'base' | 'sum' | 'repl' | 'mult' | 'none' | undefined;
    readonly accumulate: 'none' | 'always' | undefined;
    readonly xfrmType: 'pt' | 'img' | undefined;
    readonly from: string | undefined;
    readonly to: string | undefined;
    readonly by: string | undefined;
    readonly rctx: string | undefined;
    readonly override: 'normal' | 'childStyle' | undefined;
}

/** p:cMediaNode 公共媒体属性，音量单位为千分之一百分点。 @public */
export interface SlideCommonMediaNode {
    readonly cTn: SlideCommonTimeNode;
    readonly tgtEl: SlideTimeTarget;
    readonly vol: number | undefined;
    readonly mute: boolean | undefined;
    readonly numSld: number | undefined;
    readonly showWhenStopped: boolean | undefined;
}

/** 时间节点及其兼容分支。 @public */
export type SlideTimeNode =
    | { readonly type: 'par' | 'excl'; readonly cTn: SlideCommonTimeNode }
    | {
          readonly type: 'seq';
          readonly cTn: SlideCommonTimeNode;
          readonly concurrent: boolean | undefined;
          readonly prevAc: 'none' | 'skipTimed' | undefined;
          readonly nextAc: 'none' | 'seek' | undefined;
          readonly prevCondLst: readonly SlideTimeCondition[] | undefined;
          readonly nextCondLst: readonly SlideTimeCondition[] | undefined;
      }
    | {
          readonly type: 'anim';
          readonly cBhvr: SlideCommonBehavior;
          readonly by: string | undefined;
          readonly from: string | undefined;
          readonly to: string | undefined;
          readonly calcmode: 'discrete' | 'lin' | 'fmla' | undefined;
          readonly valueType: 'str' | 'num' | 'clr' | undefined;
          readonly tavLst: readonly SlideAnimationKeyframe[] | undefined;
      }
    | {
          readonly type: 'animEffect';
          readonly cBhvr: SlideCommonBehavior;
          readonly transition: 'in' | 'out' | 'none' | undefined;
          readonly filter: string | undefined;
          readonly prLst: string | undefined;
          readonly progress: SlideAnimationValue | undefined;
      }
    | {
          readonly type: 'set';
          readonly cBhvr: SlideCommonBehavior;
          readonly to: SlideAnimationValue | undefined;
      }
    | {
          readonly type: 'animClr' | 'animMotion' | 'animRot' | 'animScale' | 'cmd';
          readonly cBhvr: SlideCommonBehavior;
      }
    | {
          readonly type: 'audio';
          readonly cMediaNode: SlideCommonMediaNode;
          readonly isNarration: boolean | undefined;
      }
    | {
          readonly type: 'video';
          readonly cMediaNode: SlideCommonMediaNode;
          readonly fullScrn: boolean | undefined;
      }
    | {
          readonly type: 'alternateContent';
          readonly choices: readonly {
              readonly requires: string;
              readonly requiresNamespaces: readonly string[];
              readonly nodes: readonly SlideTimeNode[];
          }[];
          readonly fallback: { readonly nodes: readonly SlideTimeNode[] } | undefined;
      };
