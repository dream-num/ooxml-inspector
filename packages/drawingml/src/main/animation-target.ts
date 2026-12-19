import type { XmlReader } from '@ooxml-inspector/xml';
import { parseGuid, parseSignedInt, trimXmlWs } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';

const steps = ['category', 'ptInCategory', 'series', 'ptInSeries', 'allPts', 'gridLegend'] as const;

/** CT_AnimationElementChoice 图示或图表的动画目标。 @public */
export type DrawingAnimationTarget =
    | {
          readonly type: 'dgm';
          readonly id: string | undefined;
          readonly bldStep: 'sp' | 'bg' | undefined;
      }
    | {
          readonly type: 'chart';
          readonly seriesIdx: number | undefined;
          readonly categoryIdx: number | undefined;
          readonly bldStep: (typeof steps)[number];
      };

/** 读取宿主容器下唯一的图形动画目标，不检查目标是否存在。 @public */
export function readDrawingAnimationTarget(
    r: XmlReader,
    expectedNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingAnimationTarget {
    function fail(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }
    let target: DrawingAnimationTarget | undefined;
    r.readChildren((tag) => {
        if (tag.namespace !== expectedNs) return;
        if (target) fail('Duplicate graphical animation target');
        const raw = tag.attr('bldStep');
        const step = raw === undefined ? undefined : trimXmlWs(raw);
        if (tag.name === 'chart') {
            const index = (name: string) => {
                const value = tag.attr(name);
                return value === undefined
                    ? undefined
                    : parseSignedInt(value, `a:chart/@${name}`, errorCode, partPath);
            };
            target = {
                type: 'chart',
                seriesIdx: index('seriesIdx'),
                categoryIdx: index('categoryIdx'),
                bldStep:
                    steps.find((s) => s === step) ?? fail('Missing or invalid a:chart/@bldStep'),
            };
        } else if (tag.name === 'dgm') {
            if (step !== undefined && step !== 'sp' && step !== 'bg')
                fail('Invalid a:dgm/@bldStep');
            const id = tag.attr('id');
            target = {
                type: 'dgm',
                id: id === undefined ? undefined : parseGuid(id, 'a:dgm/@id', errorCode, partPath),
                bldStep: step,
            };
        } else fail(`Unexpected <a:${tag.name}> in animation target`);
        r.readChildren((child) => {
            if (child.namespace === expectedNs)
                fail(`Unexpected <a:${child.name}> in <a:${tag.name}>`);
        });
    });
    return target ?? fail('Missing <a:dgm> or <a:chart>');
}
