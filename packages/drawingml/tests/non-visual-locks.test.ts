import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    readDrawingNonVisualConnectorProps,
    readDrawingNonVisualGraphicFrameProps,
    readDrawingNonVisualGroupShapeProps,
    readDrawingNonVisualPictureProps,
    readDrawingNonVisualShapeProps,
} from '../src/index.js';

const readers = {
    cNvCxnSpPr: readDrawingNonVisualConnectorProps,
    cNvGraphicFramePr: readDrawingNonVisualGraphicFrameProps,
    cNvGrpSpPr: readDrawingNonVisualGroupShapeProps,
    cNvPicPr: readDrawingNonVisualPictureProps,
    cNvSpPr: readDrawingNonVisualShapeProps,
};

describe.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('对象非视觉属性 %s', (ns) => {
    function read(name: keyof typeof readers, body: string, attrs = '') {
        return readXml(
            `<${name} xmlns:a="${ns}" xmlns:f="urn:foreign" ${attrs}>${body}</${name}>`,
            (r) => readers[name](r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml'),
        );
    }

    it('分别保留空锁定元素、未声明和显式布尔值', () => {
        expect(read('cNvPicPr', '')).toStrictEqual({
            preferRelativeResize: undefined,
            picLocks: undefined,
            extLst: [],
        });
        expect(read('cNvPicPr', '<a:picLocks/>')).toMatchObject({
            picLocks: { noCrop: undefined, noChangeAspect: undefined, extLst: [] },
        });
        expect(
            read(
                'cNvPicPr',
                '<a:picLocks noCrop="1" noResize="0"/>',
                'preferRelativeResize="false"',
            ),
        ).toMatchObject({
            preferRelativeResize: false,
            picLocks: { noCrop: true, noResize: false },
        });
        expect(
            read('cNvGraphicFramePr', '<a:graphicFrameLocks noDrilldown="true" noSelect="1"/>'),
        ).toMatchObject({ graphicFrameLocks: { noDrilldown: true, noSelect: true } });
        expect(
            read('cNvGrpSpPr', '<a:grpSpLocks noUngrp="1" noGrp="0" noRot=" true "/>'),
        ).toMatchObject({ grpSpLocks: { noUngrp: true, noGrp: false, noRot: true } });
    });

    it('按层保留扩展，忽略外来命名空间的同名元素与属性', () => {
        const ext = (uri: string) => `<a:extLst><a:ext uri="${uri}"><f:tag/></a:ext></a:extLst>`;
        expect(
            read(
                'cNvSpPr',
                `<f:spLocks/><a:spLocks noTextEdit="0" f:noRot="1" noMove="1">${ext('lock')}</a:spLocks>${ext('props')}`,
                'txBox="true"',
            ),
        ).toMatchObject({
            txBox: true,
            spLocks: {
                noTextEdit: false,
                noRot: undefined,
                noMove: true,
                extLst: [{ type: 'unknown', uri: 'lock', node: { name: 'ext' } }],
            },
            extLst: [{ type: 'unknown', uri: 'props' }],
        });
    });

    it('保留端点原值，允许仅声明终点', () => {
        expect(
            read(
                'cNvCxnSpPr',
                '<a:cxnSpLocks noEditPoints="1" noAdjustHandles="0" noChangeShapeType="1" noChangeArrowheads="false"/><a:stCxn id="+02" idx="-0"/><a:endCxn id="4294967295" idx="4294967295"/><a:extLst/>',
            ),
        ).toMatchObject({
            cxnSpLocks: {
                noEditPoints: true,
                noAdjustHandles: false,
                noChangeShapeType: true,
                noChangeArrowheads: false,
            },
            stCxn: { id: 2, idx: 0 },
            endCxn: { id: 4294967295, idx: 4294967295 },
        });
        expect(read('cNvCxnSpPr', '<a:endCxn id="7" idx="8"/>')).toMatchObject({
            stCxn: undefined,
            endCxn: { id: 7, idx: 8 },
        });
    });

    it.each([
        ['cNvSpPr', '', 'txBox="yes"'],
        ['cNvPicPr', '', 'preferRelativeResize="2"'],
        ['cNvPicPr', '<a:picLocks noCrop="FALSE"/>'],
        ['cNvGrpSpPr', '<a:spLocks/>'],
        ['cNvGraphicFramePr', '<a:graphicFrameLocks/><a:graphicFrameLocks/>'],
        ['cNvPicPr', '<a:extLst/><a:picLocks/>'],
        ['cNvSpPr', '<a:extLst/><a:extLst/>'],
        ['cNvSpPr', '<a:spLocks><a:extLst/><a:extLst/></a:spLocks>'],
        ['cNvSpPr', '<a:spLocks><a:extLst><a:ext/></a:extLst></a:spLocks>'],
        ['cNvCxnSpPr', '<a:stCxn id="1"/>'],
        ['cNvCxnSpPr', '<a:endCxn idx="0"/>'],
        ['cNvCxnSpPr', '<a:stCxn id="-1" idx="0"/>'],
        ['cNvCxnSpPr', '<a:endCxn id="1" idx="4294967296"/>'],
        ['cNvCxnSpPr', '<a:stCxn id="1" idx="0.5"/>'],
        ['cNvCxnSpPr', '<a:stCxn id="1" idx="2"><a:extLst/></a:stCxn>'],
        ['cNvCxnSpPr', '<a:endCxn id="1" idx="0"/><a:stCxn id="1" idx="1"/>'],
        ['cNvCxnSpPr', '<a:stCxn id="1" idx="0"/><a:stCxn id="2" idx="0"/>'],
        ['cNvCxnSpPr', '<a:endCxn id="1" idx="0"/><a:cxnSpLocks/>'],
    ] as const)('拒绝非法声明 %s %s %s', (name, body, attrs?: string) => {
        expect(() => read(name, body, attrs)).toThrowError(DrawingMlError);
    });
});
