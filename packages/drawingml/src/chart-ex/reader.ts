import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';

/** MS-ODRAWXML §5.22 的 ChartEx 命名空间。 @public */
export const DRAWINGML_CHART_EX_NS = 'http://schemas.microsoft.com/office/drawing/2014/chartex';

export class ChartExReader {
    constructor(
        readonly xml: XmlReader,
        readonly path: string,
    ) {}

    fail(message: string): never {
        throw new DrawingMlError('INVALID_CHART', `${message} in ${this.path}`, {
            path: this.path,
        });
    }

    // 只匹配 cx 的直接子元素。同一位置的多个名字构成选择，是否允许重复由调用处指定。
    // 直接挂在当前元素上的 cx:extLst 在这里统一读取并返回。
    children(
        order: readonly (string | readonly string[])[],
        visit: (tag: XmlStartTag) => void,
        repeated: readonly string[] = [],
    ): readonly DrawingExtension[] {
        let extLst: readonly DrawingExtension[] = [];
        let previous = -1;
        this.xml.readChildren((tag) => {
            if (tag.namespace !== DRAWINGML_CHART_EX_NS) return;
            const i = order.findIndex((item) =>
                typeof item === 'string' ? item === tag.name : item.includes(tag.name),
            );
            if (i < 0 || i < previous || (i === previous && !repeated.includes(tag.name))) {
                this.fail(`Unexpected, duplicate or out-of-order <cx:${tag.name}>`);
            }
            previous = i;
            if (tag.name === 'extLst') {
                extLst = readDrawingExtLst(
                    this.xml,
                    DRAWINGML_CHART_EX_NS,
                    false,
                    'INVALID_CHART',
                    this.path,
                );
            } else visit(tag);
        });
        return extLst;
    }

    extensionsOnly(): readonly DrawingExtension[] {
        return this.children(['extLst'], () => {
            /* extLst 由 children 读取。 */
        });
    }

    required(tag: XmlStartTag, name: string): string {
        return tag.attr(name) ?? this.fail(`Missing ${name} on <cx:${tag.name}>`);
    }

    // ChartEx 的部分简单类型在 XSD 中使用元素文本，Excel 也会写成 val 属性。
    valueSource(tag: XmlStartTag): { source: 'val' | 'text'; raw: string } {
        const val = tag.attr('val');
        const text = trimXmlWs(this.xml.readText());
        if (val === undefined) return { source: 'text', raw: text };
        if (text) this.fail(`Both val and text on <cx:${tag.name}>`);
        return { source: 'val', raw: val };
    }

    uint(tag: XmlStartTag, name: string): number {
        return parseUnsignedInt(this.required(tag, name), name, 'INVALID_CHART', this.path);
    }

    optionalUint(tag: XmlStartTag, name: string): number | undefined {
        return tag.attr(name) === undefined ? undefined : this.uint(tag, name);
    }

    bool(tag: XmlStartTag, name: string): boolean | undefined {
        const value = tag.attr(name);
        return value === undefined
            ? undefined
            : parseXmlBoolean(value, name, 'INVALID_CHART', this.path);
    }

    enum<const T extends string>(value: string, allowed: readonly T[], name: string): T {
        return (
            allowed.find((k) => k === value) ??
            this.fail(`Invalid ${name} ${JSON.stringify(value)}`)
        );
    }

    optionalEnum<const T extends string>(
        tag: XmlStartTag,
        name: string,
        allowed: readonly T[],
    ): T | undefined {
        const value = tag.attr(name);
        return value === undefined ? undefined : this.enum(value, allowed, name);
    }
}
