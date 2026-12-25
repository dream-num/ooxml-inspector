import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { openPresentation } from '../../../src/facade/presentation/index.js';

function rel(id: string, kind: string, target: string, external = false, ns = OFFICE_REL_NS) {
    return `<Relationship Id="${id}" Type="${ns}/${kind}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
}
function rels(body: string) {
    return strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
}
function nv(kind: string) {
    return `<p:nv${kind}Pr><p:cNvPr id="1" name=""/><p:cNv${kind}Pr/><p:nvPr/></p:nv${kind}Pr>`;
}
const group = `${nv('GrpSp')}<p:grpSpPr/>`;
function frame(id: string, prefix = 'c') {
    return graphicFrame(
        prefix === 'cx'
            ? `<cx:chart xmlns:r="${OFFICE_REL_NS}" r:id="${id}"/>`
            : `<${prefix}:chart r:id="${id}"/>`,
    );
}
function graphicFrame(payload: string) {
    return `<p:graphicFrame>${nv('GraphicFrame')}<p:xfrm/><a:graphic><a:graphicData uri="data">${payload}</a:graphicData></a:graphic></p:graphicFrame>`;
}
function slide(objects = '', strict = false, attributes = '') {
    return strToU8(
        `<p:sld ${attributes} xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree>${group}${objects}</p:spTree></p:cSld></p:sld>`,
    );
}
const chart = strToU8(
    `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>`,
);
const chartEx = strToU8(
    `<chartSpace xmlns="${DRAWINGML_CHART_EX_NS}"><chartData><data id="1"><numDim type="val"><f>x</f></numDim></data></chartData><chart><plotArea><plotAreaRegion/></plotArea></chart></chartSpace>`,
);
function chartExRel(id: string, target: string, external = false) {
    return rel(
        id,
        'chartEx',
        target,
        external,
        'http://schemas.microsoft.com/office/2014/relationships',
    );
}
function deck(
    options: {
        firstSlideNum?: number;
        presentationExtLst?: string;
        first?: Uint8Array;
        secondRel?: string;
        second?: Uint8Array;
        objects?: string;
        chartRel?: string;
        chartB?: Uint8Array;
        extendedChart?: Uint8Array;
        drawing?: Uint8Array;
        extraParts?: Record<string, Uint8Array>;
    } = {},
) {
    return openPresentation(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml')),
            'deck.xml': strToU8(
                `<p:presentation ${options.firstSlideNum === undefined ? '' : `firstSlideNum="${options.firstSlideNum}"`} xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldIdLst><p:sldId id="500" r:id="first"/><p:sldId id="256" r:id="second"/></p:sldIdLst><p:notesSz cx="1" cy="1"/>${options.presentationExtLst ?? ''}</p:presentation>`,
            ),
            '_rels/deck.xml.rels': rels(
                (options.secondRel ?? rel('second', 'slide', 'second.xml')) +
                    rel('first', 'slide', 'pages/one.xml', false, OFFICE_REL_STRICT_NS),
            ),
            'pages/one.xml': options.first ?? slide(options.objects),
            'second.xml': options.second ?? slide(frame('other')),
            'pages/_rels/one.xml.rels': rels(
                rel('a', 'chart', '../a.xml') + (options.chartRel ?? rel('b', 'chart', '../b.xml')),
            ),
            '_rels/second.xml.rels': rels(
                rel('other', 'chart', 'A.XML', false, OFFICE_REL_STRICT_NS) +
                    chartExRel('alias', 'EX.XML'),
            ),
            ...options.extraParts,
            'ex.xml': options.extendedChart ?? chartEx,
            'a.xml': chart,
            'b.xml': options.chartB ?? chart,
            ...(options.drawing ? { 'cache.xml': options.drawing } : {}),
        }),
    );
}

export { chartEx, chartExRel, deck, frame, graphicFrame, group, nv, rel, rels, slide };
