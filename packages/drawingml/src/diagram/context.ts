import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { PartParseContext } from '../common/diagnostics.js';
import { readDrawingExtLst } from '../common/ext-lst.js';
import {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from '../common/namespace.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';

export const DIAGRAM_DRAWING_NS = 'http://schemas.microsoft.com/office/drawing/2008/diagram';

/** 图示子树与嵌入的 DrawingML Main 共享游标、错误路径与诊断。 */
export class DiagramContext extends PartParseContext {
    readonly main: string;
    private readonly prefix: 'dsp' | 'dgm';
    readonly ns: string;
    readonly strict: boolean;

    constructor(
        readonly r: XmlReader,
        path: string,
        root: XmlStartTag,
        name: string,
    ) {
        super(path);
        this.prefix = name === 'drawing' ? 'dsp' : 'dgm';
        this.strict = this.prefix === 'dgm' && root.namespace === DRAWINGML_DIAGRAM_STRICT_NS;
        this.ns =
            this.prefix === 'dsp'
                ? DIAGRAM_DRAWING_NS
                : this.strict
                  ? DRAWINGML_DIAGRAM_STRICT_NS
                  : DRAWINGML_DIAGRAM_NS;
        this.main = this.strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        if (root.namespace !== this.ns || root.name !== name)
            this.fail(`Expected <${this.prefix}:${name}> root`);
    }

    fail(reason: string): never {
        throw new DrawingMlError('INVALID_DRAWING', `${reason} in ${this.path}`, {
            path: this.path,
        });
    }

    required<T>(value: T | undefined, name: string): T {
        return value ?? this.fail(`Missing required ${name}`);
    }

    uint(tag: XmlStartTag, key: string) {
        return parseUnsignedInt(
            this.required(tag.attr(key), key),
            `${tag.name}/@${key}`,
            'INVALID_DRAWING',
            this.path,
        );
    }

    int(tag: XmlStartTag, key: string, min?: number) {
        const raw = tag.attr(key);
        return raw === undefined
            ? undefined
            : parseSignedInt(raw, `${tag.name}/@${key}`, 'INVALID_DRAWING', this.path, min);
    }

    bool(tag: XmlStartTag, key: string) {
        const raw = tag.attr(key);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `${tag.name}/@${key}`, 'INVALID_DRAWING', this.path);
    }

    token<T extends string>(tag: XmlStartTag, key: string, allowed: readonly T[]): T | undefined {
        const raw = tag.attr(key);
        if (raw === undefined) return undefined;
        const value = trimXmlWs(raw);
        return (
            allowed.find((x) => x === value) ??
            this.fail(`Invalid ${tag.name}/@${key}: ${JSON.stringify(raw)}`)
        );
    }

    empty() {
        this.r.readChildren((child) => {
            if (child.namespace === this.main || child.namespace === this.ns)
                this.fail(`Unexpected <${child.name}>`);
        });
    }
    /** 按顺序读取图示元素，仅指定项允许连续重复。 */
    sequence(
        order: readonly string[],
        read: (tag: XmlStartTag) => void,
        repeated: readonly string[] = [],
    ) {
        let last = -1;
        this.r.readChildren((tag) => {
            if (tag.namespace !== this.ns) {
                if (tag.namespace === this.main) this.fail(`Unexpected <a:${tag.name}>`);
                return;
            }
            const index = order.indexOf(tag.name);
            if (index < 0 || index < last || (index === last && !repeated.includes(tag.name)))
                this.fail(`Unexpected or misplaced <${this.prefix}:${tag.name}>`);
            last = index;
            read(tag);
        });
    }

    readList<T>(name: string, read: (tag: XmlStartTag) => T): readonly T[] {
        const items: T[] = [];
        this.r.readChildren((tag) => {
            if (tag.namespace !== this.ns && tag.namespace !== this.main) return;
            if (tag.namespace !== this.ns || tag.name !== name) this.fail(`Expected <dgm:${name}>`);
            items.push(read(tag));
        });
        return items;
    }

    extensions<T = never>(readKnown?: (uri: string) => T | undefined) {
        return readDrawingExtLst(
            this.r,
            this.main,
            true,
            'INVALID_DRAWING',
            this.path,
            readKnown,
            this.ns,
        );
    }
}
