export { PptxError } from './errors.js';
export type { PptxErrorCode, PptxErrorOptions } from './errors.js';
export type { XmlPartModel } from './common/part-base.js';
export { FPresentation, openPresentation } from './facade/presentation/index.js';
export type {
    OpenPresentationOptions,
    PresentationParts,
    PresentationSlideEntry,
} from './facade/presentation/index.js';
export type {
    HandoutMasterIdEntry,
    NotesMasterIdEntry,
    NotesSize,
    PresentationConformance,
    PresentationExtension,
    PresentationPart,
    SlideIdEntry,
    SlideMasterIdEntry,
    SlideSize,
    SlideSizeType,
} from './parts/presentation/index.js';
export type { UnknownExtension } from './parts/shared/ext-lst.js';
