import { office, strictOffice } from './package.js';

export const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
export const wpg = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
export const wne = 'http://schemas.microsoft.com/office/word/2006/wordml';
export const cx = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const relNs = office.slice(0, -'/officeDocument'.length);
export const strictRelNs = strictOffice.slice(0, -'/officeDocument'.length);

export function namespaces(strict = false) {
    const base = strict
        ? 'http://purl.oclc.org/ooxml/drawingml'
        : 'http://schemas.openxmlformats.org/drawingml/2006';
    return `xmlns:wp="${base}/wordprocessingDrawing" xmlns:a="${base}/main" xmlns:pic="${base}/picture"
        xmlns:c="${base}/chart" xmlns:cx="${cx}" xmlns:old="${relNs}" xmlns:r="${strict ? strictRelNs : relNs}"
        xmlns:wps="${wps}" xmlns:wpg="${wpg}" xmlns:wne="${wne}"
        xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
}

export function picture(id = 'im') {
    return `<pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="P"/><pic:cNvPicPr><a:picLocks noCrop="1"/></pic:cNvPicPr></pic:nvPicPr>
        <pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
        <pic:spPr><a:xfrm><a:off x="-1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></pic:spPr></pic:pic>`;
}

export const extent = '<wp:extent cx="914400" cy="0"/>';
export const docPr = '<wp:docPr id="1" name="D"/>';
export function inline(payload = '') {
    return `<wp:inline>${extent}${docPr}<a:graphic><a:graphicData uri="urn:test">${payload}</a:graphicData></a:graphic></wp:inline>`;
}

export function anchor(wrap = '<wp:wrapNone/>', payload = '') {
    return `<wp:anchor relativeHeight="4294967295" behindDoc="0" locked="false" layoutInCell="true" allowOverlap="1">
        <wp:simplePos x="-1pt" y="3"/><wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:posOffset>-2147483648</wp:posOffset></wp:positionV>
        ${extent}${wrap}${docPr}<a:graphic><a:graphicData uri="urn:test">${payload}</a:graphicData></a:graphic>
        <wp14:sizeRelH><wp:extent/></wp14:sizeRelH></wp:anchor>`;
}

export function alternate(choice: string, fallback?: string) {
    return `<mc:AlternateContent><mc:Choice Requires="w">${choice}</mc:Choice>${fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`;
}

export function shape(content = '') {
    return `<wps:wsp><wps:cNvSpPr/><wps:spPr/>${content}<wps:bodyPr/></wps:wsp>`;
}

export function group(items = '', name = 'wgp') {
    return `<wpg:${name}><wpg:cNvGrpSpPr/><wpg:grpSpPr/>${items}</wpg:${name}>`;
}

export function textbox(blocks: string) {
    return `<wps:txbx><w:txbxContent>${blocks}</w:txbxContent></wps:txbx>`;
}
