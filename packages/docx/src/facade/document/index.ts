import { type PartDiagnostic, PartStore } from '@ooxml-inspector/drawingml';
import {
    type CoreProperties,
    type OpenPackageOptions,
    type Package,
    type Part,
    openPackage,
} from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import {
    OFFICE_DOCUMENT_REL_TYPE,
    OFFICE_DOCUMENT_STRICT_REL_TYPE,
    type XmlPartModel,
} from '../../common/namespace.js';
import { DocxError } from '../../errors.js';
import { parseDocumentPart } from '../../parts/document/index.js';
import type { DocumentPart } from '../../parts/document/model.js';
import { parseNumberingPart } from '../../parts/numbering/index.js';
import type { NumberingPart } from '../../parts/numbering/model.js';
import { parseStylesPart } from '../../parts/styles/index.js';
import type { StylesPart } from '../../parts/styles/model.js';

/**
 * {@link openDocument} 与 {@link FDocument.open} 的 OPC 打开选项。
 * @public
 */
export type OpenDocumentOptions = OpenPackageOptions;

/**
 * 文档级 Part Model 下钻入口。
 * @public
 */
export interface DocumentParts {
    readonly document: DocumentPart;
    /** 按主文档关系加载样式定义，未声明时返回 undefined。 */
    styles(): StylesPart | undefined;
    /** 按主文档关系加载编号定义与实例，未声明时返回 undefined。 */
    numbering(): NumberingPart | undefined;
    /** 按包根关系读取核心属性，未声明时返回 undefined。 */
    coreProperties(): CoreProperties | undefined;
}

function resolveDocumentPart(pkg: Package): Part {
    const rel = pkg
        .relationships()
        .find(
            ({ type }) =>
                type === OFFICE_DOCUMENT_REL_TYPE || type === OFFICE_DOCUMENT_STRICT_REL_TYPE,
        );
    if (rel === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            'Missing officeDocument relationship in package root',
        );
    }
    const path = pkg.resolveRelTarget(rel.id);
    if (path === undefined) {
        throw new DocxError('MISSING_DOCUMENT', `External officeDocument relationship ${rel.id}`);
    }
    const part = pkg.part(path);
    if (part === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            `Missing document part ${path} referenced by ${rel.id}`,
            { path },
        );
    }
    return part;
}

/**
 * Word 文档只读门面。打开时定位并解析主文档。
 * @public
 */
export class FDocument {
    readonly parts: DocumentParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;
    private readonly store = new PartStore();

    private constructor(pkg: Package) {
        this.rawPackage = pkg;
        this.rawPart = resolveDocumentPart(pkg);
        const { document, relNs } = this.store.loadWith(
            this.rawPart,
            parseDocumentPart,
            (result) => result.document,
        );
        this.parts = {
            document,
            styles: () => this.loadRelated(`${relNs}/styles`, 'INVALID_STYLES', parseStylesPart),
            numbering: () =>
                this.loadRelated(`${relNs}/numbering`, 'INVALID_NUMBERING', parseNumberingPart),
            coreProperties: () => pkg.coreProperties(),
        };
    }

    private loadRelated<T extends XmlPartModel>(
        type: string,
        code: 'INVALID_STYLES' | 'INVALID_NUMBERING',
        parse: (part: Part) => T,
    ): T | undefined {
        const matches = this.rawPart.relationships().filter((rel) => rel.type === type);
        const rel = matches[0];
        if (rel === undefined) return undefined;
        if (matches.length > 1)
            throw new DocxError(code, `Duplicate relationships of type ${type}`, {
                path: this.rawPart.path,
            });
        const path = this.rawPart.resolveRelTarget(rel.id);
        if (path === undefined)
            throw new DocxError(code, `External relationship ${rel.id} of type ${type}`, {
                path: this.rawPart.path,
            });
        const part = this.rawPackage.part(path);
        if (part === undefined)
            throw new DocxError(code, `Missing part ${path} referenced by ${rel.id}`, { path });
        return this.store.load(part, parse);
    }

    static open(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
        return new FDocument(openPackage(bytes, options));
    }

    /** 只聚合已加载 Part 的诊断。 */
    diagnostics(): readonly PartDiagnostic[] {
        return this.store.diagnostics();
    }

    /** 与主文档 Part 共享按需解析的 XML Tree。 */
    xmlDocument(): XmlDocument {
        return this.parts.document.xmlDocument();
    }
}

/**
 * 从 OPC 包字节打开 Word 文档。
 * @public
 */
export function openDocument(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
    return FDocument.open(bytes, options);
}
