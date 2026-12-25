import { readFileSync } from 'node:fs';
import { DRAWINGML_DIAGRAM_NS } from '@ooxml-inspector/drawingml';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS } from '../../src/common/namespace.js';
import { openWorkbook } from '../../src/index.js';
import { directAnchor } from '../drawing-anchor.js';

function fixture(path: string) {
    return unzipSync(readFileSync(new URL(path, import.meta.url)));
}

function xml(files: Record<string, Uint8Array>, path: string) {
    const content = files[path];
    if (!content) expect.fail(`缺少样张部件 ${path}`);
    return strFromU8(content);
}

it('将 PowerPoint 基本列表嵌入 Excel 绘图，同时读取原有图表与五个 SmartArt 部件', () => {
    const files = fixture('../fixtures/excel-native/drawing/rounded-rectangle.xlsx');
    const ppt = fixture(
        '../../../pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx',
    );
    const types = '[Content_Types].xml';
    const overrides = xml(ppt, types).match(/<Override PartName="\/ppt\/diagrams\/[^>]+\/>/g);
    expect(overrides).toHaveLength(5);
    files[types] = strToU8(
        xml(files, types).replace(
            '</Types>',
            `${overrides?.join('').replaceAll('/ppt/', '/xl/')}</Types>`,
        ),
    );
    for (const file of ['data', 'layout', 'quickStyle', 'colors', 'drawing']) {
        const name = `diagrams/${file}1.xml`;
        const content = xml(ppt, `ppt/${name}`);
        files[`xl/${name}`] = strToU8(
            file === 'data' ? content.replace('relId="rId6"', 'relId="rId7"') : content,
        );
    }
    const drawing = 'xl/drawings/drawing1.xml';
    const rels = 'xl/drawings/_rels/drawing1.xml.rels';
    const relationships = `<Relationship Id="rId3" Type="${OFFICE_REL_NS}/diagramData" Target="../diagrams/data1.xml"/>
        <Relationship Id="rId4" Type="${OFFICE_REL_NS}/diagramLayout" Target="../diagrams/layout1.xml"/>
        <Relationship Id="rId5" Type="${OFFICE_REL_NS}/diagramQuickStyle" Target="../diagrams/quickStyle1.xml"/>
        <Relationship Id="rId6" Type="${OFFICE_REL_NS}/diagramColors" Target="../diagrams/colors1.xml"/>
        <Relationship Id="rId7" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/> `;
    files[rels] = strToU8(
        xml(files, rels).replace('</Relationships>', `${relationships}</Relationships>`),
    );
    const anchor = `<xdr:twoCellAnchor xmlns:dgm="${DRAWINGML_DIAGRAM_NS}" xmlns:r="${OFFICE_REL_NS}">
        <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>24</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="基本列表"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
        <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
        <a:graphic><a:graphicData uri="${DRAWINGML_DIAGRAM_NS}"><dgm:relIds r:dm="rId3" r:lo="rId4" r:qs="rId5" r:cs="rId6"/></a:graphicData></a:graphic>
        </xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
    files[drawing] = strToU8(xml(files, drawing).replace('</xdr:wsDr>', `${anchor}</xdr:wsDr>`));

    const wb = openWorkbook(zipSync(files));
    const parts = wb.worksheetAt(0)?.parts;
    if (!parts) expect.fail('缺少工作表');
    const frame = directAnchor(parts.drawing()?.anchors.at(-1)).object;
    expect(frame).toMatchObject({
        type: 'graphicFrame',
        graphic: { diagramRelIds: [{ dm: 'rId3', lo: 'rId4', qs: 'rId5', cs: 'rId6' }] },
    });
    expect(parts.charts()).toHaveLength(1);
    expect(parts.diagramDrawings()[0]?.spTree.children).toHaveLength(5);
    expect(parts.diagramData()[0]?.ptLst).toHaveLength(26);
    expect(parts.diagramData()[0]?.extLst?.[0]).toMatchObject({
        type: 'dataModelExt',
        relId: 'rId7',
    });
    expect(parts.diagramLayouts()[0]?.sampData?.dataModel?.ptLst).toHaveLength(6);
    expect(parts.diagramColors()[0]?.styleLbl).toHaveLength(49);
    expect(parts.diagramQuickStyles()[0]?.styleLbl).toHaveLength(49);
    expect(wb.diagnostics()).toEqual([]);
});
