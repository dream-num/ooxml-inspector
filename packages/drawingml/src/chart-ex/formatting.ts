import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from '../chart/values.js';
import type { ChartNumFmt } from '../chart/values.js';
import { DRAWINGML_MAIN_NS } from '../common/namespace.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import { readDrawingTextBody } from '../main/text-body.js';
import { DRAWINGML_CHART_EX_NS } from './reader.js';
import type { ChartExReader } from './reader.js';

export function rejectCxChildren(r: ChartExReader, tag: XmlStartTag) {
    r.xml.readChildren((child) => {
        if (child.namespace === DRAWINGML_CHART_EX_NS) {
            r.fail(`Unexpected <cx:${child.name}> in <cx:${tag.name}>`);
        }
    });
}

export function readNumberFormat(r: ChartExReader, tag: XmlStartTag): ChartNumFmt {
    const formatCode = r.required(tag, 'formatCode');
    const sourceLinked = r.bool(tag, 'sourceLinked');
    rejectCxChildren(r, tag);
    return { formatCode, sourceLinked };
}

export function readShapeProperties(r: ChartExReader, tag: XmlStartTag) {
    return readDrawingShapeProperties(r.xml, tag, DRAWINGML_MAIN_NS, 'INVALID_CHART', r.path);
}

export function readShapeWithExtensions(r: ChartExReader) {
    let spPr: DrawingShapeProperties | undefined;
    const extLst = r.children(['spPr', 'extLst'], (child) => {
        spPr = readShapeProperties(r, child);
    });
    return { spPr, extLst };
}

export function readTextProperties(r: ChartExReader) {
    return readDrawingTextBody(r.xml, DRAWINGML_MAIN_NS, 'INVALID_CHART', r.path);
}

export function readOffset(r: ChartExReader, tag: XmlStartTag) {
    return {
        top: parseChartDoubleValue(r.required(tag, 'top'), 'top', r.path),
        left: parseChartDoubleValue(r.required(tag, 'left'), 'left', r.path),
    };
}
