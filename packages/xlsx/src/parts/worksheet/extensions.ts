import type { XmlReader } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readSlicerList } from '../shared/slicer-references.js';
import type { X14SlicerListExtension } from '../shared/slicer-references.js';
import { type TimelineRefsExtension, readTimelineRefs } from '../timelines/references.js';
import { X14, readSingleChild } from './x14-common.js';
import { readX14ConditionalFormattings } from './x14-conditional-formatting.js';
import type { X14ConditionalFormattingsExtension } from './x14-conditional-formatting.js';
import { readX14DataValidations } from './x14-data-validations.js';
import type { X14DataValidationsExtension } from './x14-data-validations.js';
import { readX14SparklineGroups } from './x14-sparklines.js';
import type { X14SparklineGroupsExtension } from './x14-sparklines.js';

const CONDITIONAL_FORMATTINGS_URI = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
const DATA_VALIDATIONS_URI = '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}';
const SPARKLINE_GROUPS_URI = '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}';

/**
 * 工作表根级扩展，按 type 收窄后读取对应载荷。
 * @public
 */
export type WorksheetExtension =
    | TimelineRefsExtension
    | X14SlicerListExtension
    | X14ConditionalFormattingsExtension
    | X14DataValidationsExtension
    | X14SparklineGroupsExtension
    | UnknownExtension;

export function readWorksheetExtensions(
    r: XmlReader,
    ctx: PartParseContext,
): readonly WorksheetExtension[] {
    const { path } = ctx;
    return readExtLst<WorksheetExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_WORKSHEET',
        path,
        (reader, extTag, uri) => {
            if (!uri) return undefined;
            switch (uri.toUpperCase()) {
                case CONDITIONAL_FORMATTINGS_URI:
                    return readSingleChild(reader, X14, 'conditionalFormattings', path, () =>
                        readX14ConditionalFormattings(reader, uri, ctx, extTag.namespace),
                    );
                case DATA_VALIDATIONS_URI:
                    return readSingleChild(reader, X14, 'dataValidations', path, (tag) =>
                        readX14DataValidations(reader, tag, uri, path),
                    );
                case SPARKLINE_GROUPS_URI:
                    return readSingleChild(reader, X14, 'sparklineGroups', path, () =>
                        readX14SparklineGroups(reader, uri, ctx),
                    );
                default:
                    return readTimelineRefs(reader, path, uri) ?? readSlicerList(reader, path, uri);
            }
        },
    );
}
