import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { PptxError } from '../../../src/errors.js';
import { readCommonSlideData } from '../../../src/parts/common-slide/index.js';

const path = '/ppt/slides/slide1.xml';
const cx = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
function parse(body: string, attrs = '', strict = false) {
    const ns = strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS;
    const xml = `<p:cSld xmlns:p="${ns}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"
 xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}"
 xmlns:cx="${cx}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ${attrs}>${body}</p:cSld>`;
    return readXml(xml, (r) =>
        readCommonSlideData(r, r.readRoot(), ns, 'INVALID_PRESENTATION', path),
    );
}
function nv(kind: string, app = '<p:nvPr/>', attrs = '') {
    return `<p:nv${kind}Pr><p:cNvPr id="1" name="对象"/><p:cNv${kind}Pr${attrs}/>${app}</p:nv${kind}Pr>`;
}
const groupProps = `${nv('GrpSp')}<p:grpSpPr/>`;
function tree(objects = '') {
    return `<p:spTree>${groupProps}${objects}</p:spTree>`;
}
const content = '<p:contentPart r:id="rel1"/>';
const mod = '<p:extLst mod="1"/>';
const ext = '<p:ext uri="x"><cx:item val="7"/></p:ext>';
const tx = '<p:txBody><a:bodyPr/><a:p><a:r><a:t>文本</a:t></a:r></a:p></p:txBody>';
function shape(app = '<p:nvPr/>', tail = '') {
    return `<p:sp useBgFill="0">${nv('Sp', app, ' txBox="true"')}<p:spPr/>${tail}</p:sp>`;
}
function frame(payload: string) {
    return `<p:graphicFrame bwMode="gray">${nv('GraphicFrame')}<p:xfrm/><a:graphic><a:graphicData uri=" data ">${payload}</a:graphicData></a:graphic>${mod}</p:graphicFrame>`;
}
function alternate(branches: string) {
    return `<mc:AlternateContent>${branches}</mc:AlternateContent>`;
}

describe('公共幻灯片画布', () => {
    it('区分省略与空名称，省略与显式空扩展列表均返回空数组', () => {
        const slide = parse(tree());
        expect(slide.name).toBeUndefined();
        expect(slide.bg).toBeUndefined();
        expect(slide.extLst).toEqual([]);
        expect(slide.spTree).toMatchObject({
            type: 'grpSp',
            children: [],
            extLstMod: undefined,
            cNvPr: { id: 1, name: '对象' },
        });
        const explicitEmpty = parse(`${tree()}<p:custDataLst/><p:controls/><p:extLst/>`, 'name=""');
        expect(explicitEmpty.name).toBe('');
        expect(explicitEmpty.extLst).toEqual([]);
    });
    it('读取直接背景填充、效果后的扩展与黑白模式', () => {
        const bg = `<p:bg bwMode="grayWhite"><p:bgPr shadeToTitle="true"><a:solidFill><a:srgbClr val="F0F8FF"/></a:solidFill><a:effectLst/><p:extLst>${ext}</p:extLst></p:bgPr></p:bg>`;
        expect(parse(`${bg}${tree()}`).bg).toMatchObject({
            type: 'bgPr',
            bwMode: 'grayWhite',
            shadeToTitle: true,
            fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'F0F8FF' } },
            extLst: [{ uri: 'x' }],
        });
    });
    it('主题背景允许省略颜色，保留索引上下界', () => {
        expect(parse(`<p:bg><p:bgRef idx="0"/></p:bg>${tree()}`).bg).toStrictEqual({
            type: 'bgRef',
            bwMode: undefined,
            idx: 0,
            color: undefined,
        });
        expect(
            parse(
                `<p:bg><p:bgRef idx="4294967295"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${tree()}`,
            ).bg,
        ).toMatchObject({ idx: 4294967295, color: { type: 'schemeClr', val: 'bg1' } });
    });
    it('读取文本框、占位符、应用属性与各层扩展', () => {
        const app = `<p:nvPr isPhoto="false" userDrawn="1"><p:ph type="body" orient="vert" sz="half" idx="0" hasCustomPrompt="0"><p:extLst mod="false">${ext}</p:extLst></p:ph><a:videoFile/><p:custDataLst/><p:extLst>${ext}</p:extLst></p:nvPr>`;
        const slide = parse(
            tree(`${shape(app, `<p:style/>${tx}${mod}`)}<p:extLst mod="1">${ext}</p:extLst>`),
        );
        expect(slide.spTree.children[0]).toMatchObject({
            type: 'sp',
            txBox: true,
            useBgFill: false,
            extLstMod: true,
            nvPr: {
                isPhoto: false,
                userDrawn: true,
                ph: {
                    type: 'body',
                    orient: 'vert',
                    sz: 'half',
                    idx: 0,
                    hasCustomPrompt: false,
                    extLstMod: false,
                    extLst: [{ uri: 'x' }],
                },
                extLst: [{ uri: 'x' }],
            },
            txBody: { paragraphs: [{ runs: [{ t: '文本' }] }] },
        });
        expect(slide.spTree.extLstMod).toBe(true);
        const node = slide.spTree.extLst[0]?.node;
        expect(node?.name).toBe('ext');
        expect(node?.namespace).toBe(PRESENTATION_NS);
        expect(node?.children()[0]?.name).toBe('item');
        expect(node?.children()[0]?.namespace).toBe(cx);
        expect(node?.rawStr()).toBe(ext);
        expect(JSON.stringify(slide)).toContain('item');
    });
    it('组合内按顺序保留图片、连接线与内容引用', () => {
        const pic = `<p:pic>${nv('Pic')}<p:blipFill><a:blip r:embed="pic1"/></p:blipFill><p:spPr/><p:style/>${mod}</p:pic>`;
        const line = `<p:cxnSp>${nv('CxnSp')}<p:spPr/><p:style/>${mod}</p:cxnSp>`;
        expect(
            parse(tree(`<p:grpSp>${groupProps}${pic}${line}${content}${mod}</p:grpSp>`)).spTree
                .children,
        ).toMatchObject([
            {
                type: 'grpSp',
                extLstMod: true,
                children: [
                    { type: 'pic', blipFill: { blip: { embed: 'pic1' } }, extLstMod: true },
                    { type: 'cxnSp', extLstMod: true },
                    { type: 'contentPart', rId: 'rel1' },
                ],
            },
        ]);
    });
    it('跳过表格载荷，分别提取普通图表和扩展图表引用', () => {
        const items = [
            '<a:tbl><c:chart/></a:tbl>',
            '<c:chart r:id="c1"/>',
            '<cx:chart r:id="cx1"/>',
        ]
            .map(frame)
            .join('');
        expect(parse(tree(items)).spTree.children).toMatchObject([
            {
                type: 'graphicFrame',
                bwMode: 'gray',
                extLstMod: true,
                graphic: { uri: 'data', chartRId: undefined, chartExRId: undefined },
            },
            { graphic: { chartRId: 'c1' } },
            { graphic: { chartExRId: 'cx1' } },
        ]);
    });
    it('Strict 下按宿主切换填充、图表和关系命名空间', () => {
        const slide = parse(
            `<p:bg><p:bgPr><a:noFill/><a:effectDag/></p:bgPr></p:bg>${tree(`${frame('<c:chart r:id="c2"/>')}${content}`)}`,
            '',
            true,
        );
        expect(slide.bg).toMatchObject({ fill: { type: 'noFill' } });
        expect(slide.spTree.children).toMatchObject([
            { graphic: { chartRId: 'c2' } },
            { rId: 'rel1' },
        ]);
    });
    const choice = `<mc:Choice xmlns:q="urn:q" Requires=" q  cx ">${content}${shape()}</mc:Choice>`;
    const fallback = '<mc:Fallback/>';
    it('按分支作用域解析前缀，区分空回退和缺失回退', () => {
        const branches = `${choice}<mc:Choice Requires="a"/><mc:Fallback>${content}</mc:Fallback>`;
        expect(
            parse(
                tree(
                    `${alternate(branches)}${alternate(choice)}${alternate(`${choice}${fallback}`)}`,
                ),
            ).spTree.children,
        ).toMatchObject([
            {
                type: 'alternateContent',
                choices: [
                    {
                        requires: ' q  cx ',
                        requiresNamespaces: ['urn:q', cx],
                        objects: [{ type: 'contentPart' }, { type: 'sp' }],
                    },
                    { requiresNamespaces: [DRAWINGML_MAIN_NS], objects: [] },
                ],
                fallback: { objects: [{ rId: 'rel1' }] },
            },
            { fallback: undefined },
            { fallback: { objects: [] } },
        ]);
    });

    function invalid(body: string) {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ name: 'PptxError', code: 'INVALID_PRESENTATION', path }),
        );
    }
    it.each([
        '',
        fallback,
        '<mc:Choice/>',
        '<mc:Choice Requires=" "/>',
        '<mc:Choice Requires="bad"/>',
        '<mc:Choice Requires="a:b"/>',
        '<mc:Choice Requires="xmlns"/>',
        `${choice}${fallback}${fallback}`,
        `${choice}${fallback}${choice}`,
        `${choice}<mc:Fallback><p:sp/></mc:Fallback>`,
    ])('拒绝非法兼容分支 #%#', (branches) => invalid(tree(alternate(branches))));
    it.each([
        '',
        `${tree()}${tree()}`,
        `${tree()}<p:bg><p:bgRef idx="1"/></p:bg>`,
        `${tree()}<p:controls/><p:custDataLst/>`,
        `${tree()}<p:controls/><p:controls/>`,
        '<p:spTree/>',
        tree(`${mod}${content}`),
        tree('<p:extLst mod="yes"/>'),
    ])('拒绝画布与组合结构错误 #%#', invalid);
    it.each([
        '',
        '<p:bgPr/>',
        '<p:bgRef/>',
        '<p:bgRef idx="-1"/>',
        '<p:bgRef idx="4294967296"/>',
        '<p:bgRef idx="1"><a:schemeClr val="bg1"/><a:schemeClr val="bg2"/></p:bgRef>',
        '<p:bgPr><a:noFill/></p:bgPr><p:bgRef idx="1"/>',
        '<p:bgRef idx="0"/><p:bgRef idx="1"/>',
        '<p:bgPr><a:noFill/><a:grpFill/></p:bgPr>',
        '<p:bgPr><a:effectLst/><a:noFill/></p:bgPr>',
        '<p:bgPr><a:noFill/><a:effectLst/><a:effectDag/></p:bgPr>',
        '<p:bgPr><a:noFill/><p:extLst/><a:effectLst/></p:bgPr>',
    ])('拒绝背景结构错误 #%#', (body) => invalid(`<p:bg>${body}</p:bg>${tree()}`));
    it('拒绝非法黑白模式', () => invalid(`<p:bg bwMode="bad"><p:bgRef idx="1"/></p:bg>${tree()}`));
    it.each(['type="bad"', 'orient="bad"', 'sz="bad"', 'idx="-1"', 'hasCustomPrompt="yes"'])(
        '拒绝非法占位符属性 %s',
        (attr) => invalid(tree(shape(`<p:nvPr><p:ph ${attr}/></p:nvPr>`))),
    );
    it.each([
        '<a:videoFile/><p:ph/>',
        '<a:audioFile/><a:videoFile/>',
        '<p:extLst/><p:custDataLst/>',
        '<p:ph><p:extLst mod="2"/></p:ph>',
    ])('拒绝应用属性结构错误 #%#', (body) => invalid(tree(shape(`<p:nvPr>${body}</p:nvPr>`))));
    it.each([
        '<p:sp><p:spPr/></p:sp>',
        shape().replace('<p:nvPr/>', ''),
        shape().replace('<p:cNvSpPr txBox="true"/>', ''),
        shape().replace('<p:spPr/>', ''),
        shape(undefined, `${tx}<p:style/>`),
        shape(undefined, '<p:style/><p:style/>'),
        `<p:pic>${nv('Pic')}<p:spPr/></p:pic>`,
        `<p:cxnSp>${nv('CxnSp')}</p:cxnSp>`,
        frame('').replace('<p:xfrm/>', ''),
        `<p:graphicFrame>${nv('GraphicFrame')}<p:xfrm/></p:graphicFrame>`,
        frame('').replace(' uri=" data "', ''),
        frame('<c:chart/>'),
        frame('<cx:chart r:id=" "/>'),
        frame('<c:chart r:id="a"/><c:chart r:id="b"/>'),
        '<p:contentPart/>',
        '<p:contentPart r:id=" "/>',
    ])('拒绝形状必填项缺失、重复和乱序 #%#', (item) => invalid(tree(item)));
    it('按宿主错误码包装 DrawingML 错误并保留原始原因', () => {
        try {
            parse(tree().replace('id="1"', 'id="-1"'));
        } catch (err) {
            expect(err).toBeInstanceOf(PptxError);
            expect(err).toMatchObject({
                code: 'INVALID_PRESENTATION',
                path,
                cause: expect.any(DrawingMlError),
            });
            return;
        }
        expect.fail('应拒绝非法图形编号');
    });
    it('缺少非视觉属性时优先报告结构错误，跳过后续非法图形属性的解析', () => {
        expect(() => parse(tree('<p:sp><p:spPr><a:xfrm rot="bad"/></p:spPr></p:sp>'))).toThrow(
            /nvSpPr/,
        );
    });
    it('组合和兼容分支共同限制递归深度', () => {
        let body = content;
        for (let i = 0; i < 17; i++) {
            body = alternate(
                `<mc:Choice Requires="a"><p:grpSp>${groupProps}${body}</p:grpSp></mc:Choice>`,
            );
        }
        expect(() => parse(tree(body))).toThrow(/nesting/);
    });
});
