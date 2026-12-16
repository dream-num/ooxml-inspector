import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表打印选项（对应 `<printOptions>`，ECMA-376 Part 1 §18.3.1.70）。
 * @public
 */
export interface PrintOptions {
    readonly horizontalCentered: boolean | undefined;
    readonly verticalCentered: boolean | undefined;
    readonly headings: boolean | undefined;
    readonly gridLines: boolean | undefined;
    readonly gridLinesSet: boolean | undefined;
}

/**
 * 读取 `<printOptions>` 元素属性。
 */
export function readPrintOptions(tag: XmlStartTag, partPath: string): PrintOptions {
    return {
        horizontalCentered: parseOptionalBool(
            tag.attr('horizontalCentered'),
            'horizontalCentered',
            partPath,
        ),
        verticalCentered: parseOptionalBool(
            tag.attr('verticalCentered'),
            'verticalCentered',
            partPath,
        ),
        headings: parseOptionalBool(tag.attr('headings'), 'headings', partPath),
        gridLines: parseOptionalBool(tag.attr('gridLines'), 'gridLines', partPath),
        gridLinesSet: parseOptionalBool(tag.attr('gridLinesSet'), 'gridLinesSet', partPath),
    };
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <printOptions> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
