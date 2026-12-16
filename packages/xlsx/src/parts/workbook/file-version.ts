import type { XmlStartTag } from '@ooxml-inspector/xml';

import { XlsxError } from '../../errors.js';

/**
 * 工作簿文件版本信息（对应 `<fileVersion>`，ECMA-376 Part 1 §18.2.10）。
 * @public
 */
export interface FileVersion {
    readonly appName: string | undefined;
    readonly lastEdited: string | undefined;
    readonly lowestEdited: string | undefined;
    readonly rupBuild: string | undefined;
    readonly codeName: string | undefined;
}

const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/**
 * 读取 `<fileVersion>` 元素属性。
 */
export function readFileVersion(tag: XmlStartTag, partPath: string): FileVersion {
    const rawCodeName = tag.attr('codeName');
    let codeName: string | undefined;
    if (rawCodeName !== undefined) {
        const trimmed = rawCodeName.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
        if (!GUID_PATTERN.test(trimmed)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid codeName GUID ${JSON.stringify(rawCodeName)} on <fileVersion> in ${partPath}`,
                { path: partPath },
            );
        }
        codeName = trimmed;
    }

    return {
        appName: tag.attr('appName'),
        lastEdited: tag.attr('lastEdited'),
        lowestEdited: tag.attr('lowestEdited'),
        rupBuild: tag.attr('rupBuild'),
        codeName,
    };
}
