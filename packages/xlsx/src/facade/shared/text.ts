import { trimXmlWs } from '../../common/xml-attr.js';
import type { RichText } from '../../parts/shared/rich-text.js';

export function resolveText(text: string, preserveSpace?: boolean): string {
    return preserveSpace === true ? text : trimXmlWs(text);
}

/** Excel 按每个 `<t>` 的 `xml:space` 分别处理空白，再拼接正文，排除注音。 */
export function resolveRichTextValue(text: RichText): string {
    let value = resolveText(text.t ?? '', text.preserveSpace);
    for (const run of text.r) {
        value += resolveText(run.t, run.preserveSpace);
    }
    return value;
}
