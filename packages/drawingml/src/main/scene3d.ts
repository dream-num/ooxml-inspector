import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import { parsePercentage, parsePositiveFixedAngle, parseSignedInt } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';
import { type DrawingCoordinate, parseDrawingCoordinate } from './geometry.js';
import { readToken } from './tokens.js';

const CAMERAS = [
    'legacyObliqueTopLeft',
    'legacyObliqueTop',
    'legacyObliqueTopRight',
    'legacyObliqueLeft',
    'legacyObliqueFront',
    'legacyObliqueRight',
    'legacyObliqueBottomLeft',
    'legacyObliqueBottom',
    'legacyObliqueBottomRight',
    'legacyPerspectiveTopLeft',
    'legacyPerspectiveTop',
    'legacyPerspectiveTopRight',
    'legacyPerspectiveLeft',
    'legacyPerspectiveFront',
    'legacyPerspectiveRight',
    'legacyPerspectiveBottomLeft',
    'legacyPerspectiveBottom',
    'legacyPerspectiveBottomRight',
    'orthographicFront',
    'isometricTopUp',
    'isometricTopDown',
    'isometricBottomUp',
    'isometricBottomDown',
    'isometricLeftUp',
    'isometricLeftDown',
    'isometricRightUp',
    'isometricRightDown',
    'isometricOffAxis1Left',
    'isometricOffAxis1Right',
    'isometricOffAxis1Top',
    'isometricOffAxis2Left',
    'isometricOffAxis2Right',
    'isometricOffAxis2Top',
    'isometricOffAxis3Left',
    'isometricOffAxis3Right',
    'isometricOffAxis3Bottom',
    'isometricOffAxis4Left',
    'isometricOffAxis4Right',
    'isometricOffAxis4Bottom',
    'obliqueTopLeft',
    'obliqueTop',
    'obliqueTopRight',
    'obliqueLeft',
    'obliqueRight',
    'obliqueBottomLeft',
    'obliqueBottom',
    'obliqueBottomRight',
    'perspectiveFront',
    'perspectiveLeft',
    'perspectiveRight',
    'perspectiveAbove',
    'perspectiveBelow',
    'perspectiveAboveLeftFacing',
    'perspectiveAboveRightFacing',
    'perspectiveContrastingLeftFacing',
    'perspectiveContrastingRightFacing',
    'perspectiveHeroicLeftFacing',
    'perspectiveHeroicRightFacing',
    'perspectiveHeroicExtremeLeftFacing',
    'perspectiveHeroicExtremeRightFacing',
    'perspectiveRelaxed',
    'perspectiveRelaxedModerately',
] as const;
const LIGHT_RIGS = [
    'legacyFlat1',
    'legacyFlat2',
    'legacyFlat3',
    'legacyFlat4',
    'legacyNormal1',
    'legacyNormal2',
    'legacyNormal3',
    'legacyNormal4',
    'legacyHarsh1',
    'legacyHarsh2',
    'legacyHarsh3',
    'legacyHarsh4',
    'threePt',
    'balanced',
    'soft',
    'harsh',
    'flood',
    'contrasting',
    'morning',
    'sunrise',
    'sunset',
    'chilly',
    'freezing',
    'flat',
    'twoPt',
    'glow',
    'brightRoom',
] as const;
const LIGHT_DIRECTIONS = ['tl', 't', 'tr', 'l', 'r', 'bl', 'b', 'br'] as const;

/** 相机或光照的旋转（`a:rot`），三个角度均以 1/60000 度表示。
 * @public
 */
export interface DrawingSphereCoords {
    readonly lat: number;
    readonly lon: number;
    readonly rev: number;
}

/** 场景相机。`fov` 以 1/60000 度表示，`zoom` 以千分之一百分点表示，省略时不补默认值。
 * @public
 */
export interface DrawingCamera {
    readonly prst: (typeof CAMERAS)[number];
    readonly fov: number | undefined;
    readonly zoom: number | undefined;
    readonly rot: DrawingSphereCoords | undefined;
}

/** 场景光照（`a:lightRig`）。
 * @public
 */
export interface DrawingLightRig {
    readonly rig: (typeof LIGHT_RIGS)[number];
    readonly dir: (typeof LIGHT_DIRECTIONS)[number];
    readonly rot: DrawingSphereCoords | undefined;
}

/** 三维锚点（`a:anchor`）。
 * @public
 */
export interface DrawingPoint3D {
    readonly x: DrawingCoordinate;
    readonly y: DrawingCoordinate;
    readonly z: DrawingCoordinate;
}

/** 三维向量（`a:norm`、`a:up`）。
 * @public
 */
export interface DrawingVector3D {
    readonly dx: DrawingCoordinate;
    readonly dy: DrawingCoordinate;
    readonly dz: DrawingCoordinate;
}

/** 效果的背景平面（`a:backdrop`）。
 * @public
 */
export interface DrawingBackdrop {
    readonly anchor: DrawingPoint3D;
    readonly norm: DrawingVector3D;
    readonly up: DrawingVector3D;
    readonly extLst: readonly DrawingExtension[];
}

/** 三维场景（`a:scene3d`，ECMA-376 Part 1 §20.1.4.1.26）。
 * @public
 */
export interface DrawingScene3D {
    readonly camera: DrawingCamera;
    readonly lightRig: DrawingLightRig;
    readonly backdrop: DrawingBackdrop | undefined;
    readonly extLst: readonly DrawingExtension[];
}

export function readDrawingScene3D(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingScene3D {
    function fail(message: string): never {
        throw new DrawingMlError(errorCode, `${message} in ${partPath}`, { path: partPath });
    }
    function required(tag: XmlStartTag, name: string): string {
        return tag.attr(name) ?? fail(`Missing ${name} on <a:${tag.name}>`);
    }
    function token<T extends string>(tag: XmlStartTag, name: string, values: readonly T[]): T {
        return (
            readToken(tag, name, values, errorCode, partPath) ??
            fail(`Missing ${name} on <a:${tag.name}>`)
        );
    }

    // 场景及其子结构的各个子元素最多出现一次。
    function sequence(parent: string, names: readonly string[], visit: (tag: XmlStartTag) => void) {
        let prev = -1;
        r.readChildren((child) => {
            if (child.namespace !== dmlNs) return;
            const index = names.indexOf(child.name);
            if (index <= prev)
                fail(`Unexpected, duplicate or out-of-order <a:${child.name}> in <a:${parent}>`);
            prev = index;
            visit(child);
        });
    }
    function leaf(tag: XmlStartTag) {
        r.readChildren((child) => {
            if (child.namespace === dmlNs) fail(`Unexpected <a:${child.name}> in <a:${tag.name}>`);
        });
    }
    function rotation(parent: string): DrawingSphereCoords | undefined {
        let rot: DrawingSphereCoords | undefined;
        sequence(parent, ['rot'], (tag) => {
            const angle = (name: string) =>
                parsePositiveFixedAngle(
                    required(tag, name),
                    `<a:rot ${name}>`,
                    errorCode,
                    partPath,
                );
            rot = { lat: angle('lat'), lon: angle('lon'), rev: angle('rev') };
            leaf(tag);
        });
        return rot;
    }
    function readBackdrop(): DrawingBackdrop {
        let anchor: DrawingPoint3D | undefined;
        let norm: DrawingVector3D | undefined;
        let up: DrawingVector3D | undefined;
        let extLst: readonly DrawingExtension[] = [];
        sequence('backdrop', ['anchor', 'norm', 'up', 'extLst'], (tag) => {
            if (tag.name === 'extLst') {
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
                return;
            }
            const coord = (name: string) =>
                parseDrawingCoordinate(
                    required(tag, name),
                    `<a:${tag.name} ${name}>`,
                    errorCode,
                    partPath,
                );
            if (tag.name === 'anchor') {
                anchor = { x: coord('x'), y: coord('y'), z: coord('z') };
            } else {
                const vector = { dx: coord('dx'), dy: coord('dy'), dz: coord('dz') };
                if (tag.name === 'norm') norm = vector;
                else up = vector;
            }
            leaf(tag);
        });
        if (!anchor || !norm || !up) fail('<a:backdrop> requires <a:anchor>, <a:norm> and <a:up>');
        return { anchor, norm, up, extLst };
    }

    let camera: DrawingCamera | undefined;
    let lightRig: DrawingLightRig | undefined;
    let backdrop: DrawingBackdrop | undefined;
    let extLst: readonly DrawingExtension[] = [];
    sequence('scene3d', ['camera', 'lightRig', 'backdrop', 'extLst'], (tag) => {
        switch (tag.name) {
            case 'camera': {
                const fov = tag.attr('fov');
                const zoom = tag.attr('zoom');
                camera = {
                    prst: token(tag, 'prst', CAMERAS),
                    fov:
                        fov === undefined
                            ? undefined
                            : parseSignedInt(
                                  fov,
                                  '<a:camera fov>',
                                  errorCode,
                                  partPath,
                                  0,
                                  10800000,
                              ),
                    zoom:
                        zoom === undefined
                            ? undefined
                            : parsePercentage(
                                  zoom,
                                  dmlNs === DRAWINGML_MAIN_STRICT_NS,
                                  'positivePercentage',
                                  '<a:camera zoom>',
                                  errorCode,
                                  partPath,
                              ),
                    rot: rotation(tag.name),
                };
                break;
            }
            case 'lightRig':
                lightRig = {
                    rig: token(tag, 'rig', LIGHT_RIGS),
                    dir: token(tag, 'dir', LIGHT_DIRECTIONS),
                    rot: rotation(tag.name),
                };
                break;
            case 'backdrop':
                backdrop = readBackdrop();
                break;
            case 'extLst':
                extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
                break;
        }
    });
    if (!camera || !lightRig) fail('<a:scene3d> requires <a:camera> and <a:lightRig>');
    return { camera, lightRig, backdrop, extLst };
}
