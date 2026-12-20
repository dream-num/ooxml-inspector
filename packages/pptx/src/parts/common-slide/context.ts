import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    PartParseContext,
} from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_STRICT_NS,
} from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { ModifiedExtensions } from './types.js';

/** 同一画布内共享游标、命名空间、非致命诊断与宿主 Part 的错误上下文。 */
export class SlideContext extends PartParseContext {
    readonly dmlNs: string;
    readonly diagramNs: string;
    readonly chartNs: string;
    readonly relNs: string;
    constructor(
        readonly r: XmlReader,
        readonly pmlNs: string,
        readonly code: PptxErrorCode,
        path: string,
    ) {
        super(path);
        const strict = pmlNs === PRESENTATION_STRICT_NS;
        this.dmlNs = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        this.diagramNs = strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS;
        this.chartNs = strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
        this.relNs = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    }

    fail(message: string): never {
        throw new PptxError(this.code, `${message} in ${this.path}`, { path: this.path });
    }

    required<T>(value: T | undefined, name: string): T {
        if (value === undefined) this.fail(`Missing required ${name}`);
        return value;
    }

    bool(tag: XmlStartTag, name: string) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        return parseXmlBoolean(raw) ?? this.fail(`Invalid boolean ${tag.name}/@${name}`);
    }

    idx(tag: XmlStartTag) {
        const raw = tag.attr('idx');
        if (raw === undefined) return undefined;
        return parseUnsignedInt(raw) ?? this.fail(`Invalid ${tag.name}/@idx`);
    }

    enumAttr<const T extends string>(
        tag: XmlStartTag,
        name: string,
        values: readonly T[],
    ): T | undefined {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = trimXmlWs(raw);
        return (
            values.find((item) => item === value) ??
            this.fail(`Invalid ${tag.name}/@${name} ${JSON.stringify(raw)}`)
        );
    }

    relId(tag: XmlStartTag, ns = this.relNs): string {
        const id = tag.attr('id', ns);
        if (id === undefined || !trimXmlWs(id)) this.fail(`Missing required r:id on <${tag.name}>`);
        return id;
    }

    extensions() {
        return readExtLst(this.r, this.pmlNs, this.code, this.path);
    }

    modifiedExtensions(tag?: XmlStartTag): ModifiedExtensions {
        if (!tag) return { extLstMod: undefined, extLst: [] };
        return { extLstMod: this.bool(tag, 'mod'), extLst: this.extensions() };
    }

    /** 单次出现的子元素按序读取。选择组可将多个标签归入同一个位置。 */
    sequence(
        parent: XmlStartTag,
        order: readonly string[],
        read: (child: XmlStartTag, key: string) => void,
        options?: {
            pmlOnly?: boolean;
            /** 非宿主包装已被读取时，返回它占用的宿主子元素位置。 */
            readForeign?: (child: XmlStartTag) => string | undefined;
            required?: readonly string[];
            classify?: (child: XmlStartTag) => string | undefined;
        },
    ) {
        let last = -1;
        const advance = (stage: number) => {
            // 跳过必填位置时立即报错，避免后续子树的错误掩盖首个结构错误。
            for (let i = last + 1; i < stage; i++) {
                const name = order[i];
                if (name !== undefined && options?.required?.includes(name)) {
                    this.fail(
                        `Missing required <${name.startsWith('#') ? name.slice(1) : name}> in <${parent.name}>`,
                    );
                }
            }
            last = stage;
        };
        this.r.readChildren((child) => {
            const foreign =
                child.namespace !== this.pmlNs &&
                (options?.pmlOnly || child.namespace !== this.dmlNs);
            const key = foreign
                ? options?.readForeign?.(child)
                : (options?.classify?.(child) ??
                  (child.namespace === this.pmlNs ? child.name : `a:${child.name}`));
            if (key === undefined) return;
            const stage = order.indexOf(key);
            if (stage <= last)
                this.fail(
                    `Unexpected, duplicate or out-of-order <${child.name}> in <${parent.name}>`,
                );
            advance(stage);
            if (!foreign) read(child, key);
        });
        advance(order.length);
    }
}
