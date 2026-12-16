import type { XmlReader } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { X14, readSingleChild } from './x14-common.js';
import { readX14SparklineGroups } from './x14-sparklines.js';
import type { X14SparklineGroupsExtension } from './x14-sparklines.js';

const SPARKLINE_GROUPS_URI = '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}';

/**
 * 工作表根级扩展，按 type 收窄后读取对应载荷。
 * @public
 */
export type WorksheetExtension = X14SparklineGroupsExtension | UnknownExtension;

export function readWorksheetExtensions(r: XmlReader, path: string): readonly WorksheetExtension[] {
    return readExtLst<X14SparklineGroupsExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_WORKSHEET',
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() !== SPARKLINE_GROUPS_URI) return undefined;
            return readSingleChild(reader, X14, 'sparklineGroups', path, () =>
                readX14SparklineGroups(reader, uri, path),
            );
        },
    );
}
