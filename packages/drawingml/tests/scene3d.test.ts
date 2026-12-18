import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import {
    readDrawingGroupShapeProperties,
    readDrawingShapeProperties,
} from '../src/main/shape-props.js';

function properties(content: string, strict = false, group = false) {
    const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
    const host = group ? 'grpSpPr' : 'spPr';
    return readXml(`<a:${host} xmlns:a="${ns}" xmlns:x="urn:other">${content}</a:${host}>`, (r) => {
        const read = group ? readDrawingGroupShapeProperties : readDrawingShapeProperties;
        return read(r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml');
    });
}

const camera = '<a:camera prst="orthographicFront"/>';
const light = '<a:lightRig rig="threePt" dir="t"/>';
const rot = '<a:rot lat="0" lon="21599999" rev="60000"/>';
const anchor = '<a:anchor x="-1.5mm" y="+30" z="0"/>';
const norm = '<a:norm dx="0" dy="0" dz="100000"/>';
const up = '<a:up dx="-1" dy="2pt" dz="0"/>';
const ext = '<a:extLst><a:ext uri="urn:first"><x:data flag="1"/></a:ext></a:extLst>';
const scene = (content: string) => `<a:scene3d>${content}</a:scene3d>`;
const plane = (content: string) => `<a:backdrop>${content}</a:backdrop>`;
const base = camera + light;

describe('绘图三维场景', () => {
    it('区分省略、零和显式默认值，忽略其他命名空间的同名元素', () => {
        expect(properties('<x:scene3d/>').scene3d).toBeUndefined();
        expect(properties(scene(`<x:camera/>${base}`)).scene3d).toStrictEqual({
            camera: { prst: 'orthographicFront', zoom: undefined, fov: undefined, rot: undefined },
            lightRig: { rig: 'threePt', dir: 't', rot: undefined },
            backdrop: undefined,
            extLst: [],
        });
        const explicit = scene(camera.replace('/>', ' zoom="100000" fov="0"/>') + light);
        expect(properties(explicit).scene3d?.camera).toMatchObject({ zoom: 100000, fov: 0 });
    });
    it('Strict 组合形状保留两套旋转、不同单位和两层独立扩展', () => {
        const xml = scene(
            `<a:camera prst=" perspectiveFront " zoom="123.4567%" fov="10800000">${rot}</a:camera>
    <a:lightRig rig="brightRoom" dir="br"><a:rot lat="2" lon="3" rev="4"/></a:lightRig>${plane(anchor + norm + up + ext)}${ext.replace('urn:first', 'urn:second')}`,
        );
        const s = properties(xml, true, true).scene3d;
        expect(s?.camera).toEqual({
            prst: 'perspectiveFront',
            zoom: 123456.7,
            fov: 10800000,
            rot: { lat: 0, lon: 21599999, rev: 60000 },
        });
        expect(s?.lightRig).toEqual({
            rig: 'brightRoom',
            dir: 'br',
            rot: { lat: 2, lon: 3, rev: 4 },
        });
        expect(s?.backdrop).toMatchObject({
            anchor: { x: '-1.5mm', y: 30, z: 0 },
            norm: { dx: 0, dy: 0, dz: 100000 },
            up: { dx: -1, dy: '2pt', dz: 0 },
        });
        expect(s?.extLst[0]?.uri).toBe('urn:second');
        const inner = s?.backdrop?.extLst[0];
        expect(inner?.uri).toBe('urn:first');
        expect(inner?.node.child('data', 'urn:other')?.attr('flag')).toBe('1');
    });
    it.each(['125000', '125%', '0%', '0'])('Transitional 缩放 %s', (zoom) => {
        expect(
            properties(scene(camera.replace('/>', ` zoom="${zoom}"/>`) + light)).scene3d?.camera
                .zoom,
        ).toBe(zoom.startsWith('0') ? 0 : 125000);
    });
    it('Strict 不接受整数缩放', () => {
        expect(() =>
            properties(scene(camera.replace('/>', ' zoom="125000"/>') + light), true),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING' }));
    });
    it.each([
        '',
        camera,
        light,
        light + camera,
        camera + base,
        base + light,
        `${base}<a:other/>`,
        `<x:camera/>${light}`,
        `<a:camera/>${light}`,
        `<a:camera prst="front"/>${light}`,
        ...[
            'zoom="-1%"',
            'zoom="-1"',
            'zoom="2147483648"',
            'fov="10800001"',
            'fov="-1"',
            'fov="1.1"',
        ].map((attr) => camera.replace('/>', ` ${attr}/>`) + light),
        ...[
            rot + rot,
            rot.replace('21599999', '21600000'),
            rot.replace('lat="0"', 'lat="-1"'),
            rot.replace('rev="60000"', ''),
            rot.replace('/>', '><a:rot/></a:rot>'),
            '<a:other/>',
        ].map((body) => `<a:camera prst="orthographicFront">${body}</a:camera>${light}`),
        ...['rig="flat"', 'dir="t"', 'rig="bad" dir="t"', 'rig="flat" dir="ctr"'].map(
            (attrs) => `${camera}<a:lightRig ${attrs}/>`,
        ),
        camera + light.replace('/>', `>${rot}${rot}</a:lightRig>`),
        ...[
            norm + up,
            anchor + up,
            anchor + norm,
            anchor + up + norm,
            anchor + norm + up + up,
            anchor + norm + up + ext + ext,
            anchor.replace(' y="+30"', '') + norm + up,
            anchor + norm.replace('100000', '2px') + up,
            anchor + norm + up.replace('/>', '><a:other/></a:up>'),
        ].map((body) => base + plane(body)),
        base + ext + ext,
        base + ext + plane(anchor + norm + up),
        base + plane(anchor + norm + up).repeat(2),
        `${base}<a:extLst><a:ext/></a:extLst>`,
    ])('拒绝非法场景并报告绘图路径 %#', (body) => {
        expect(() => properties(scene(body))).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
