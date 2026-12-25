import type { PresentationSection } from '../../parts/presentation/extensions.js';
import type { FSlide } from '../slide/index.js';

/** 演示文稿中的节，按需读取节内幻灯片。 @public */
export class FSection {
    /** 节的 GUID，保留声明中的大小写。 */
    readonly id: string;
    /** 原始节名，允许空串和同名节。 */
    readonly name: string;
    /** 按声明顺序保留全部页标识，包括演示文稿页列表中不存在的标识。 */
    readonly slideIds: readonly number[];
    private cachedSlides: readonly FSlide[] | undefined;

    /** @internal */
    constructor(
        readonly partModel: PresentationSection,
        private readonly slideById: (id: number) => FSlide | undefined,
    ) {
        this.id = partModel.id;
        this.name = partModel.name;
        this.slideIds = partModel.sldIdLst;
    }

    /**
     * 按声明顺序复用幻灯片门面，跳过悬空页标识，原始 slideIds 保持不变。
     * 不推断未归属页的归属，因此各节 slides() 的并集不保证覆盖全部幻灯片。
     * 命中的页面加载失败时立即抛错，仅在全部成功后缓存列表。
     */
    slides(): readonly FSlide[] {
        if (this.cachedSlides) return this.cachedSlides;
        const slides: FSlide[] = [];
        for (const id of this.slideIds) {
            const slide = this.slideById(id);
            if (slide !== undefined) slides.push(slide);
        }
        this.cachedSlides = slides;
        return slides;
    }
}
