import type { ColorMapping, ColorSchemeIndex } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';

/**
 * 颜色映射声明，区分沿用母版与显式覆写。
 * @public
 */
export type ColorMappingOverride =
    | { readonly type: 'master' }
    | { readonly type: 'override'; readonly mapping: ColorMapping };

const indices: readonly ColorSchemeIndex[] = [
    'dk1',
    'lt1',
    'dk2',
    'lt2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
];

export function readColorMapping(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: PptxErrorCode,
    partPath: string,
): ColorMapping {
    function slot(name: keyof ColorMapping): ColorSchemeIndex {
        const value = trimXmlWs(tag.attr(name) ?? '');
        const index = indices.find((item) => item === value);
        if (index === undefined) {
            throw new PptxError(
                errorCode,
                `Missing or invalid ${tag.name}/@${name} in ${partPath}`,
                { path: partPath },
            );
        }
        return index;
    }
    const mapping = {
        bg1: slot('bg1'),
        tx1: slot('tx1'),
        bg2: slot('bg2'),
        tx2: slot('tx2'),
        accent1: slot('accent1'),
        accent2: slot('accent2'),
        accent3: slot('accent3'),
        accent4: slot('accent4'),
        accent5: slot('accent5'),
        accent6: slot('accent6'),
        hlink: slot('hlink'),
        folHlink: slot('folHlink'),
    };
    let seenExtLst = false;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (child.name !== 'extLst' || seenExtLst) {
            throw new PptxError(
                errorCode,
                `Unexpected or duplicate <${child.name}> in <${tag.name}>`,
                { path: partPath },
            );
        }
        seenExtLst = true;
        r.skipElement();
    });
    return mapping;
}

export function readColorMappingOverride(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: PptxErrorCode,
    partPath: string,
): ColorMappingOverride {
    let choice: ColorMappingOverride | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (choice !== undefined) {
            throw new PptxError(errorCode, `Multiple color mappings in <${tag.name}>`, {
                path: partPath,
            });
        }
        if (child.name === 'masterClrMapping') {
            r.readChildren((item) => {
                if (item.namespace === dmlNs) {
                    throw new PptxError(
                        errorCode,
                        `Unexpected <${item.name}> in <masterClrMapping>`,
                        { path: partPath },
                    );
                }
            });
            choice = { type: 'master' };
        } else if (child.name === 'overrideClrMapping') {
            choice = {
                type: 'override',
                mapping: readColorMapping(r, child, dmlNs, errorCode, partPath),
            };
        } else {
            throw new PptxError(errorCode, `Unexpected <${child.name}> in <${tag.name}>`, {
                path: partPath,
            });
        }
    });
    if (choice === undefined) {
        throw new PptxError(errorCode, `Missing color mapping in <${tag.name}>`, {
            path: partPath,
        });
    }
    return choice;
}
