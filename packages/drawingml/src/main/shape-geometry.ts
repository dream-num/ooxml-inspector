import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { MAX_SIGNED_INT, MIN_SIGNED_INT, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';
import { MAX_COORD_EMU, MIN_COORD_EMU, parsePositiveCoordinate } from './geometry.js';

/** 几何导向值（CT_GeomGuide），保留原公式，不求值。 @public */
export interface DrawingGeomGuide {
    readonly name: string;
    readonly fmla: string;
}

/** 可调整的点（CT_AdjPoint2D），坐标允许整数、带单位的度量或导向值名称。 @public */
export interface DrawingAdjPoint2D {
    readonly x: number | string;
    readonly y: number | string;
}

/** 笛卡尔或极坐标调整手柄，角度用 1/60000 度或导向值名称表示。 @public */
export type DrawingAdjustHandle =
    | {
          readonly type: 'ahXY';
          readonly gdRefX: string | undefined;
          readonly minX: number | string | undefined;
          readonly maxX: number | string | undefined;
          readonly gdRefY: string | undefined;
          readonly minY: number | string | undefined;
          readonly maxY: number | string | undefined;
          readonly pos: DrawingAdjPoint2D;
      }
    | {
          readonly type: 'ahPolar';
          readonly gdRefR: string | undefined;
          readonly minR: number | string | undefined;
          readonly maxR: number | string | undefined;
          readonly gdRefAng: string | undefined;
          readonly minAng: number | string | undefined;
          readonly maxAng: number | string | undefined;
          readonly pos: DrawingAdjPoint2D;
      };

/** 形状连接点和连接角度（CT_ConnectionSite）。 @public */
export interface DrawingConnectionSite {
    readonly ang: number | string;
    readonly pos: DrawingAdjPoint2D;
}

/** 路径命令。贝塞尔曲线的控制点在前，终点在后。 @public */
export type DrawingPathCommand =
    | { readonly type: 'close' }
    | { readonly type: 'moveTo'; readonly pt: DrawingAdjPoint2D }
    | { readonly type: 'lnTo'; readonly pt: DrawingAdjPoint2D }
    | { readonly type: 'quadBezTo'; readonly pt: readonly [DrawingAdjPoint2D, DrawingAdjPoint2D] }
    | {
          readonly type: 'cubicBezTo';
          readonly pt: readonly [DrawingAdjPoint2D, DrawingAdjPoint2D, DrawingAdjPoint2D];
      }
    | {
          readonly type: 'arcTo';
          readonly wR: number | string;
          readonly hR: number | string;
          readonly stAng: number | string;
          readonly swAng: number | string;
      };

/** 单条路径的局部坐标系、绘制属性和有序命令（CT_Path2D）。 @public */
export interface DrawingPath2D {
    readonly w: number | undefined;
    readonly h: number | undefined;
    readonly fill:
        | 'none'
        | 'norm'
        | 'lighten'
        | 'lightenLess'
        | 'darken'
        | 'darkenLess'
        | undefined;
    readonly stroke: boolean | undefined;
    readonly extrusionOk: boolean | undefined;
    readonly commands: readonly DrawingPathCommand[];
}

/** 自定义几何图形（CT_CustomGeometry2D，ECMA-376 Part 1 §20.1.9.8）。 @public */
export interface DrawingCustomGeometry {
    readonly avLst: readonly DrawingGeomGuide[] | undefined;
    readonly gdLst: readonly DrawingGeomGuide[] | undefined;
    readonly ahLst: readonly DrawingAdjustHandle[] | undefined;
    readonly cxnLst: readonly DrawingConnectionSite[] | undefined;
    readonly rect: Readonly<Record<'l' | 't' | 'r' | 'b', number | string>> | undefined;
    readonly pathLst: readonly DrawingPath2D[];
}

/** 预设几何图形（CT_PresetGeometry2D，ECMA-376 Part 1 §20.1.9.18）。 @public */
export interface DrawingPresetGeometry {
    readonly prst: string;
    readonly avLst: readonly DrawingGeomGuide[] | undefined;
}

const ORDER = ['avLst', 'gdLst', 'ahLst', 'cxnLst', 'rect', 'pathLst'];

function token(raw: string): string {
    return trimXmlWs(raw).replace(/[ \t\r\n]+/g, ' ');
}

// ST_AdjCoordinate 和 ST_AdjAngle 的第二个联合成员都是 xsd:token。
// 只有匹配首个成员的整数转为数值，保留 3cd4 等名称和带单位的坐标。
function adjustable(raw: string, angle = false): number | string {
    const value = token(raw);
    if (!/^[+-]?\d+$/.test(value)) return value;
    const n = Number(value);
    const valid = angle
        ? n >= MIN_SIGNED_INT && n <= MAX_SIGNED_INT
        : n >= MIN_COORD_EMU && n <= MAX_COORD_EMU;
    return valid ? (n === 0 ? 0 : n) : value;
}

/** @internal */
export class ShapeGeometryReader {
    constructor(
        private readonly reader: XmlReader,
        private readonly ns: string,
        private readonly code: DrawingMlErrorCode,
        private readonly path: string,
    ) {}

    private fail(message: string): never {
        throw new DrawingMlError(this.code, `${message} in ${this.path}`, { path: this.path });
    }

    private required(tag: XmlStartTag, name: string): string {
        return tag.attr(name) ?? this.fail(`Missing required ${name} on <a:${tag.name}>`);
    }

    private children(visit: (child: XmlStartTag) => void): void {
        this.reader.readChildren((child) => {
            if (child.namespace === this.ns) visit(child);
        });
    }

    private leaf<T>(value: T): T {
        this.children((child) => this.fail(`Unexpected <a:${child.name}> inside geometry leaf`));
        return value;
    }

    private list<T>(name: string, read: (child: XmlStartTag) => T): T[] {
        const entries: T[] = [];
        this.children((child) => {
            if (child.name !== name) this.fail(`Expected <a:${name}>, got <a:${child.name}>`);
            entries.push(read(child));
        });
        return entries;
    }

    private guides(): DrawingGeomGuide[] {
        return this.list('gd', (gd) =>
            this.leaf({ name: token(this.required(gd, 'name')), fmla: this.required(gd, 'fmla') }),
        );
    }

    readPreset(tag: XmlStartTag): DrawingPresetGeometry {
        const prst = trimXmlWs(this.required(tag, 'prst'));
        return { prst, avLst: this.readAdjustments(tag) };
    }

    readAdjustments(tag: XmlStartTag): readonly DrawingGeomGuide[] | undefined {
        let avLst: DrawingGeomGuide[] | undefined;
        this.children((child) => {
            if (child.name !== 'avLst' || avLst)
                this.fail(`Unexpected <a:${child.name}> in <a:${tag.name}>`);
            avLst = this.guides();
        });
        return avLst;
    }

    readCustom(): DrawingCustomGeometry {
        let avLst: DrawingGeomGuide[] | undefined;
        let gdLst: DrawingGeomGuide[] | undefined;
        let ahLst: DrawingAdjustHandle[] | undefined;
        let cxnLst: DrawingConnectionSite[] | undefined;
        let rect: DrawingCustomGeometry['rect'];
        let pathLst: DrawingPath2D[] | undefined;
        let stage = -1;
        this.children((child) => {
            const index = ORDER.indexOf(child.name);
            if (index <= stage)
                this.fail(
                    `Unexpected, duplicate or out-of-order <a:${child.name}> in <a:custGeom>`,
                );
            stage = index;
            switch (child.name) {
                case 'avLst':
                    avLst = this.guides();
                    break;
                case 'gdLst':
                    gdLst = this.guides();
                    break;
                case 'ahLst': {
                    const handles: DrawingAdjustHandle[] = [];
                    this.children((handle) => handles.push(this.handle(handle)));
                    ahLst = handles;
                    break;
                }
                case 'cxnLst':
                    cxnLst = this.list('cxn', (cxn) => ({
                        ang: adjustable(this.required(cxn, 'ang'), true),
                        pos: this.position(),
                    }));
                    break;
                case 'rect':
                    rect = this.leaf({
                        l: adjustable(this.required(child, 'l')),
                        t: adjustable(this.required(child, 't')),
                        r: adjustable(this.required(child, 'r')),
                        b: adjustable(this.required(child, 'b')),
                    });
                    break;
                case 'pathLst':
                    pathLst = this.list('path', (path) => this.readPath(path));
                    break;
            }
        });
        if (!pathLst) this.fail('Missing <a:pathLst> in <a:custGeom>');
        return { avLst, gdLst, ahLst, cxnLst, rect, pathLst };
    }

    private point(tag: XmlStartTag): DrawingAdjPoint2D {
        return this.leaf({
            x: adjustable(this.required(tag, 'x')),
            y: adjustable(this.required(tag, 'y')),
        });
    }

    private position(): DrawingAdjPoint2D {
        let pos: DrawingAdjPoint2D | undefined;
        this.children((child) => {
            if (child.name !== 'pos' || pos)
                this.fail(`Unexpected <a:${child.name}>, expected one <a:pos>`);
            pos = this.point(child);
        });
        return pos ?? this.fail('Missing <a:pos>');
    }

    private handle(tag: XmlStartTag): DrawingAdjustHandle {
        const type = tag.name;
        const ref = (name: string) => {
            const raw = tag.attr(name);
            return raw === undefined ? undefined : token(raw);
        };
        const limit = (name: string, angle = false) => {
            const raw = tag.attr(name);
            return raw === undefined ? undefined : adjustable(raw, angle);
        };
        if (type === 'ahXY')
            return {
                type,
                gdRefX: ref('gdRefX'),
                minX: limit('minX'),
                maxX: limit('maxX'),
                gdRefY: ref('gdRefY'),
                minY: limit('minY'),
                maxY: limit('maxY'),
                pos: this.position(),
            };
        if (type === 'ahPolar')
            return {
                type,
                gdRefR: ref('gdRefR'),
                minR: limit('minR'),
                maxR: limit('maxR'),
                gdRefAng: ref('gdRefAng'),
                minAng: limit('minAng', true),
                maxAng: limit('maxAng', true),
                pos: this.position(),
            };
        this.fail(`Unexpected <a:${type}> in <a:ahLst>`);
    }

    private readPath(tag: XmlStartTag): DrawingPath2D {
        const size = (name: string) => {
            const raw = tag.attr(name);
            return raw === undefined
                ? undefined
                : parsePositiveCoordinate(raw, `<a:path ${name}>`, this.code, this.path);
        };
        const flag = (name: string) => {
            const raw = tag.attr(name);
            return raw === undefined
                ? undefined
                : parseXmlBoolean(raw, `<a:path ${name}>`, this.code, this.path);
        };
        const raw = tag.attr('fill');
        const fill = raw === undefined ? undefined : trimXmlWs(raw);
        if (
            fill !== undefined &&
            fill !== 'none' &&
            fill !== 'norm' &&
            fill !== 'lighten' &&
            fill !== 'lightenLess' &&
            fill !== 'darken' &&
            fill !== 'darkenLess'
        )
            this.fail(`Invalid fill ${JSON.stringify(raw)} on <a:path>`);
        const w = size('w');
        const h = size('h');
        const stroke = flag('stroke');
        const extrusionOk = flag('extrusionOk');
        const commands: DrawingPathCommand[] = [];
        this.children((child) => commands.push(this.command(child)));
        return { w, h, fill, stroke, extrusionOk, commands };
    }

    private command(tag: XmlStartTag): DrawingPathCommand {
        const type = tag.name;
        if (type === 'close') return this.leaf({ type });
        if (type === 'arcTo')
            return this.leaf({
                type,
                wR: adjustable(this.required(tag, 'wR')),
                hR: adjustable(this.required(tag, 'hR')),
                stAng: adjustable(this.required(tag, 'stAng'), true),
                swAng: adjustable(this.required(tag, 'swAng'), true),
            });
        if (type !== 'moveTo' && type !== 'lnTo' && type !== 'quadBezTo' && type !== 'cubicBezTo') {
            this.fail(`Unexpected <a:${type}> in <a:path>`);
        }
        const expected = type === 'cubicBezTo' ? 3 : type === 'quadBezTo' ? 2 : 1;
        const points: DrawingAdjPoint2D[] = [];
        this.children((child) => {
            if (child.name !== 'pt' || points.length >= expected) {
                this.fail(
                    `Unexpected <a:${child.name}> in <a:${type}>, expected ${expected} points`,
                );
            }
            points.push(this.point(child));
        });
        const [a, b, c] = points;
        if ((type === 'moveTo' || type === 'lnTo') && a) return { type, pt: a };
        if (type === 'quadBezTo' && a && b) return { type, pt: [a, b] };
        if (type === 'cubicBezTo' && a && b && c) return { type, pt: [a, b, c] };
        this.fail(`Invalid number of points in <a:${type}>: ${points.length}`);
    }
}
