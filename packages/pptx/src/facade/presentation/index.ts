import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import { parsePresentationPart } from '../../parts/presentation/index.js';
import type { NotesSize, PresentationPart, SlideSize } from '../../parts/presentation/index.js';

/**
 * {@link openPresentation} 与 {@link FPresentation.open} 的打开选项。
 * @public
 */
export type OpenPresentationOptions = OpenPackageOptions;

/**
 * 演示文稿中按播放顺序列出的幻灯片条目元信息（0-based `index`）。
 * @public
 */
export interface PresentationSlideEntry {
    readonly index: number;
    readonly id: number;
    readonly rId: string;
}

/**
 * 演示文稿级 1:1 OOXML Part Model 下钻入口（`pres.parts`）。
 * @public
 */
export interface PresentationParts {
    readonly presentation: PresentationPart;
    coreProperties(): CoreProperties | undefined;
}

function resolvePresentationPart(pkg: Package): Part {
    const rel = pkg.relationships().find((item) => isOfficeRelType(item.type, 'officeDocument'));
    if (rel === undefined) {
        throw new PptxError(
            'MISSING_PRESENTATION',
            'Missing officeDocument relationship in package root relationships',
        );
    }
    if (rel.targetMode === 'External') {
        throw new PptxError(
            'MISSING_PRESENTATION',
            `officeDocument relationship ${rel.id} cannot be External`,
        );
    }
    const targetPath = pkg.resolveRelTarget(rel.id);
    const part = pkg.resolveRel(rel.id);
    if (part === undefined) {
        throw new PptxError(
            'MISSING_PRESENTATION',
            `Presentation part ${targetPath ?? rel.target} referenced by ${rel.id} does not exist`,
            targetPath !== undefined ? { path: targetPath } : undefined,
        );
    }
    return part;
}

/**
 * PresentationML 演示文稿只读高层门面（Facade）。
 * @public
 */
export class FPresentation {
    readonly slideSize: SlideSize | undefined;
    readonly notesSize: NotesSize;
    readonly firstSlideNum: number;
    readonly slideCount: number;
    readonly slideEntries: readonly PresentationSlideEntry[];
    readonly parts: PresentationParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;

    private readonly _presentationPart: PresentationPart;

    private constructor(pkg: Package, presentationPart: PresentationPart) {
        this.rawPackage = pkg;
        this.rawPart = presentationPart.rawPart;
        this._presentationPart = presentationPart;
        this.slideSize = presentationPart.sldSz;
        this.notesSize = presentationPart.notesSz;
        this.firstSlideNum = presentationPart.firstSlideNum ?? 1;
        this.slideEntries = presentationPart.sldIds.map((entry, index) => ({
            index,
            id: entry.id,
            rId: entry.rId,
        }));
        this.slideCount = this.slideEntries.length;
        this.parts = {
            presentation: presentationPart,
            coreProperties: () => pkg.coreProperties(),
        };
    }

    /**
     * 从 `.pptx` / `.pptm` / `.potx` 原始字节流打开只读演示文稿门面。
     */
    static open(bytes: Uint8Array, options?: OpenPresentationOptions): FPresentation {
        const pkg = openPackage(bytes, options);
        const presPart = resolvePresentationPart(pkg);
        const parsed = parsePresentationPart(presPart);
        return new FPresentation(pkg, parsed);
    }

    /**
     * 按需懒解析并缓存 `ppt/presentation.xml` 完整的只读 `XmlDocument`。
     */
    xmlDocument(): XmlDocument {
        return this._presentationPart.xmlDocument();
    }
}

/**
 * 从 `.pptx` / `.pptm` / `.potx` 原始字节流打开只读演示文稿门面（等价于 {@link FPresentation.open}）。
 * @public
 */
export function openPresentation(
    bytes: Uint8Array,
    options?: OpenPresentationOptions,
): FPresentation {
    return FPresentation.open(bytes, options);
}
