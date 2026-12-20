import type { SlideContext } from '../common-slide/context.js';

/** 自定义数据列表（ECMA-376 Part 1 §19.3.1.18）。关系 ID 属于声明所在的部件。 @public */
export interface CustomerDataList {
    readonly custData: readonly { readonly rId: string }[];
    readonly tags: { readonly rId: string } | undefined;
}

export function readCustomerDataList(ctx: SlideContext): CustomerDataList {
    const custData: { rId: string }[] = [];
    let tags: CustomerDataList['tags'];
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.dmlNs) ctx.fail(`Unexpected <a:${child.name}> in custDataLst`);
        if (child.namespace !== ctx.pmlNs) return;
        if (tags || (child.name !== 'custData' && child.name !== 'tags'))
            ctx.fail(`Unexpected <${child.name}> in custDataLst`);
        const rId = ctx.required(child.attr('id', ctx.relNs), `${child.name}/@r:id`);
        ctx.sequence(child, [], () => {});
        if (child.name === 'tags') tags = { rId };
        else custData.push({ rId });
    });
    return { custData, tags };
}
