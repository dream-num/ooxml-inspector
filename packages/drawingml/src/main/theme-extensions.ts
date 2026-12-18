import type { XmlReader } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension, UnknownDrawingExtension } from '../common/ext-lst.js';
import { parseGuid } from '../common/values.js';
import { DrawingMlError } from '../errors.js';

const THM15_NS = 'http://schemas.microsoft.com/office/thememl/2012/main';
const THEME_FAMILY_URI = '{05A4C25C-085E-4340-85A3-A5531E510DB2}';

/**
 * 已应用的主题及其变体（[MS-ODRAWXML] §2.4.3.1 `CT_ThemeFamily`）。
 * @public
 */
export interface ThemeFamilyExtension {
    readonly type: 'themeFamily';
    readonly uri: string;
    readonly name: string;
    /** 主题 GUID。 */
    readonly id: string;
    /** 变体 GUID。 */
    readonly vid: string;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 主题根元素下的扩展条目。
 * @public
 */
export type ThemeExtension = ThemeFamilyExtension | UnknownDrawingExtension;

export function readThemeExtLst(
    r: XmlReader,
    dmlNs: string,
    partPath: string,
): readonly ThemeExtension[] {
    // [MS-ODRAWXML] §2.2.8 列出命名空间 URI，Excel 样张使用 GUID。
    return readDrawingExtLst<ThemeFamilyExtension>(
        r,
        dmlNs,
        true,
        'INVALID_THEME',
        partPath,
        (uri) =>
            uri === THM15_NS || uri.toUpperCase() === THEME_FAMILY_URI
                ? readThemeFamily(r, uri, dmlNs, partPath)
                : undefined,
    );
}

function readThemeFamily(
    r: XmlReader,
    uri: string,
    dmlNs: string,
    partPath: string,
): ThemeFamilyExtension {
    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_THEME', `${reason} in ${partPath}`, { path: partPath });
    }
    let result: ThemeFamilyExtension | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== THM15_NS || child.name !== 'themeFamily') {
            invalid('Expected a single <thm15:themeFamily> in <a:ext>');
        }
        const name = child.attr('name') ?? invalid('Missing name on <thm15:themeFamily>');
        const guid = (key: 'id' | 'vid') =>
            parseGuid(
                child.attr(key) ?? invalid(`Missing ${key} on <thm15:themeFamily>`),
                `<thm15:themeFamily ${key}>`,
                'INVALID_THEME',
                partPath,
            );
        const id = guid('id');
        const vid = guid('vid');
        let extLst: readonly DrawingExtension[] | undefined;
        r.readChildren((item) => {
            if (extLst !== undefined || item.namespace !== THM15_NS || item.name !== 'extLst') {
                invalid('Unexpected child of <thm15:themeFamily>');
            }
            extLst = readDrawingExtLst(r, dmlNs, true, 'INVALID_THEME', partPath);
        });
        result = { type: 'themeFamily', uri, name, id, vid, extLst: extLst ?? [] };
    });
    return result ?? invalid('Missing <thm15:themeFamily> in <a:ext>');
}
