import type { XmlReader } from '@ooxml-inspector/xml';
import { parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';

const diagrams = ['allAtOnce', 'one', 'lvlOne', 'lvlAtOnce'] as const;
const charts = ['allAtOnce', 'series', 'category', 'seriesEl', 'categoryEl'] as const;

/** DrawingML 图形子元素的动画构建声明（§20.1.2.2）。 @public */
export type DrawingAnimationBuild =
    | {
          readonly type: 'bldDgm';
          readonly bld: (typeof diagrams)[number] | undefined;
          readonly rev: boolean | undefined;
      }
    | {
          readonly type: 'bldChart';
          readonly bld: (typeof charts)[number] | undefined;
          readonly animBg: boolean | undefined;
      };

/** 从当前宿主容器读取 CT_AnimationGraphicalObjectBuildProperties 的唯一分支。 @public */
export function readDrawingAnimationBuild(
    r: XmlReader,
    expectedNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingAnimationBuild {
    function fail(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }
    let result: DrawingAnimationBuild | undefined;
    r.readChildren((tag) => {
        if (tag.namespace !== expectedNs) return;
        if (result) fail('Duplicate graphical object build');
        const bld = <T extends string>(values: readonly T[]) => {
            const raw = tag.attr('bld');
            if (raw === undefined) return undefined;
            const token = trimXmlWs(raw);
            return values.find((value) => value === token) ?? fail(`Invalid a:${tag.name}/@bld`);
        };
        const bool = (name: string) => {
            const raw = tag.attr(name);
            return raw === undefined
                ? undefined
                : parseXmlBoolean(raw, `a:${tag.name}/@${name}`, errorCode, partPath);
        };
        if (tag.name === 'bldDgm')
            result = { type: 'bldDgm', bld: bld(diagrams), rev: bool('rev') };
        else if (tag.name === 'bldChart')
            result = { type: 'bldChart', bld: bld(charts), animBg: bool('animBg') };
        else fail(`Unexpected graphical object build <a:${tag.name}>`);
        r.readChildren((child) => {
            if (child.namespace === expectedNs)
                fail(`Unexpected <a:${child.name}> in <a:${tag.name}>`);
        });
    });
    return result ?? fail('Missing <a:bldDgm> or <a:bldChart>');
}
