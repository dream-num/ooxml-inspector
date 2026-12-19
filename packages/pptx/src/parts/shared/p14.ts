import type { SlideContext } from '../common-slide/context.js';

export const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';

/** MS-PPTX §2.3.4.6。保留单位、小数和省略态。 */
export function timeOffset(ctx: SlideContext, value: string | undefined, field: string) {
    if (value !== undefined && !/^\d+(?:\.\d+)?(?:h|min|s|ms|µs|ns)?$/i.test(value))
        ctx.fail(`Invalid ${field}`);
    return value;
}
