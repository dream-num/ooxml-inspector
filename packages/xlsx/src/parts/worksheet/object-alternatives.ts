import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type WorksheetControlEntry, readControl } from './controls.js';
import { type WorksheetOleObjectEntry, readOleObject } from './ole-objects.js';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const MAX_DEPTH = 32;

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path });
}

export function isAlternateContent(tag: XmlStartTag): boolean {
    return tag.namespace === MC && tag.name === 'AlternateContent';
}

function invalidAttributes(tag: XmlStartTag) {
    return tag
        .attrs()
        .some(
            (a) =>
                (!a.namespace && !(tag.name === 'Choice' && a.name === 'Requires')) ||
                (a.namespace === MC && a.name === 'Requires') ||
                (a.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                    (a.name === 'lang' || a.name === 'space')),
        );
}

type Scope = 'worksheet' | 'control' | 'oleObject';
interface Entries {
    controls: WorksheetControlEntry[];
    oleObjects: WorksheetOleObjectEntry[];
    seenOleObjects: boolean;
    pastOleObjects: boolean;
}

// 同一工作表序列至多一个对象列表。Choice 与 Fallback 各自使用独立的序列。
function assertOlePosition(entries: Entries, path: string) {
    if (entries.seenOleObjects) throw invalid(path, 'Duplicate <oleObjects>');
    if (entries.pastOleObjects) throw invalid(path, 'Out-of-order <oleObjects>');
}

export function checkOleOrder(entries: Entries, name: string, path: string) {
    if (name === 'oleObjects') return;
    if (
        name === 'controls' ||
        name === 'webPublishItems' ||
        name === 'tableParts' ||
        name === 'extLst'
    ) {
        entries.pastOleObjects = true;
    } else if (entries.seenOleObjects) {
        throw invalid(path, `Unexpected <${name}> after <oleObjects>`);
    }
}

function containsOleObject(items: readonly WorksheetOleObjectEntry[]): boolean {
    return items.some(
        (item) =>
            item.type === 'oleObject' ||
            item.choices.some((choice) => containsOleObject(choice.oleObjects)) ||
            (item.fallback && containsOleObject(item.fallback.oleObjects)),
    );
}

export function readObjectList(
    r: XmlReader,
    path: string,
    ns: string | undefined,
    scope: 'control' | 'oleObject',
    entries: Entries,
    depth = 0,
) {
    if (scope === 'oleObject') {
        assertOlePosition(entries, path);
        entries.seenOleObjects = true;
    } else {
        entries.pastOleObjects = true;
    }
    const items = scope === 'control' ? entries.controls : entries.oleObjects;
    const before = items.length;
    readEntries(r, path, ns, scope, entries, depth);
    if (
        items.length === before ||
        (scope === 'oleObject' && !containsOleObject(entries.oleObjects))
    )
        throw invalid(path, `Missing <${scope}> in <${scope}s>`);
}

function readEntries(
    r: XmlReader,
    path: string,
    ns: string | undefined,
    scope: Scope,
    entries: Entries,
    depth: number,
) {
    let hasControls = false;
    r.readChildren((child) => {
        if (isAlternateContent(child)) {
            readObjectAlternatives(r, child, path, ns, scope, entries, depth + 1);
            return;
        }
        // 控件沿用自身的 SpreadsheetML 识别规则，OLE 声明与工作表使用同一变体。
        if (scope === 'control' || (scope === 'worksheet' && child.name === 'controls')) {
            if (!isSpreadsheetNs(child.namespace)) return;
        } else if (child.namespace !== ns) return;
        if (scope === 'worksheet') {
            checkOleOrder(entries, child.name, path);
            if (child.name === 'oleObject')
                throw invalid(path, 'Missing <oleObjects> around <oleObject>');
            if (child.name === 'controls') {
                if (hasControls)
                    throw invalid(path, 'Duplicate <controls> in compatibility branch');
                hasControls = true;
                readObjectList(r, path, child.namespace, 'control', entries, depth);
            } else if (child.name === 'oleObjects') {
                readObjectList(r, path, ns, 'oleObject', entries, depth);
            }
            return;
        }
        if (child.name !== scope) throw invalid(path, `Unexpected <${child.name}> in <${scope}s>`);
        if (scope === 'control') entries.controls.push(readControl(r, child, path));
        else entries.oleObjects.push(readOleObject(r, child, path));
    });
}

// 工作表根级同一分支可同时包裹两种列表。游标只消费一次，各模型分别保留完整分支位置。
export function readObjectAlternatives(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    ns: string | undefined,
    scope: Scope,
    out: Entries,
    depth = 1,
) {
    if (depth > MAX_DEPTH) throw invalid(path, 'Excessive nesting of object alternatives');
    const choices: Array<Entries & { requires: string; requiresNamespaces: string[] }> = [];
    let fallback: Entries | undefined;
    let malformed = invalidAttributes(tag);
    let hasControls = scope === 'control';
    let hasOleObjects = scope === 'oleObject';
    // 分支继承同一段前序声明。读完所有互斥分支后，再把每条路径的约束带给后续兄弟。
    let { seenOleObjects, pastOleObjects } = out;
    r.readChildren((branch) => {
        if (isSpreadsheetNs(branch.namespace)) {
            if (['controls', 'control', 'oleObjects', 'oleObject'].includes(branch.name))
                throw invalid(
                    path,
                    `Unexpected <${branch.name}> directly in <mc:AlternateContent>`,
                );
            malformed = true;
            return;
        }
        if (branch.namespace !== MC) return;
        malformed ||= invalidAttributes(branch);
        if (branch.name !== 'Choice' && branch.name !== 'Fallback') {
            malformed = true;
            return;
        }
        const entries: Entries = {
            controls: [],
            oleObjects: [],
            seenOleObjects: out.seenOleObjects,
            pastOleObjects: out.pastOleObjects,
        };
        readEntries(r, path, ns, scope, entries, depth);
        seenOleObjects ||= entries.seenOleObjects;
        pastOleObjects ||= entries.pastOleObjects;
        hasControls ||= entries.controls.length > 0;
        hasOleObjects ||= entries.oleObjects.length > 0;
        if (branch.name === 'Choice') {
            const requires = branch.attr('Requires') ?? '';
            const prefixes = trimXmlWs(requires);
            if (fallback || !prefixes) {
                malformed = true;
                return;
            }
            const requiresNamespaces: string[] = [];
            for (const prefix of prefixes.split(/[\t\n\r ]+/)) {
                const uri = branch.resolveNamespace(prefix);
                if (prefix === 'xmlns' || prefix.includes(':') || !uri) {
                    malformed = true;
                    return;
                }
                requiresNamespaces.push(uri);
            }
            choices.push({ requires, requiresNamespaces, ...entries });
        } else {
            if (fallback || !choices.length) malformed = true;
            fallback = entries;
        }
    });
    if (scope === 'worksheet') {
        out.seenOleObjects = seenOleObjects;
        out.pastOleObjects = pastOleObjects;
    }
    if (!hasControls && !hasOleObjects) return;
    if (malformed || !choices.length)
        throw invalid(path, 'Invalid <mc:AlternateContent> for worksheet objects');
    if (hasControls)
        out.controls.push({
            type: 'alternateContent',
            scope: scope === 'worksheet' ? 'controls' : 'control',
            choices: choices.map(({ requires, requiresNamespaces, controls }) => ({
                requires,
                requiresNamespaces,
                controls,
            })),
            fallback: fallback && { controls: fallback.controls },
        });
    if (hasOleObjects)
        out.oleObjects.push({
            type: 'alternateContent',
            scope: scope === 'worksheet' ? 'oleObjects' : 'oleObject',
            choices: choices.map(({ requires, requiresNamespaces, oleObjects }) => ({
                requires,
                requiresNamespaces,
                oleObjects,
            })),
            fallback: fallback && { oleObjects: fallback.oleObjects },
        });
}
