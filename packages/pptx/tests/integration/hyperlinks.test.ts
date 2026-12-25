import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS } from '../../src/common/namespace.js';
import { openPresentation } from '../../src/index.js';

it('在两页母本上复现标题形状和副标题文字共用指定页关系', () => {
    const files = unzipSync(
        readFileSync(
            new URL(
                '../fixtures/powerpoint-native/presentation/slides-and-size.pptx',
                import.meta.url,
            ),
        ),
    );
    const slide = 'ppt/slides/slide1.xml';
    const rels = 'ppt/slides/_rels/slide1.xml.rels';
    const page = files[slide];
    const relationships = files[rels];
    if (!page || !relationships) expect.fail('缺少第一页或关系表');
    const link = '<a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump"/>';
    files[slide] = strToU8(
        strFromU8(page)
            .replace('<a:extLst>', `${link}<a:extLst>`)
            .replace('/><a:t>Subtitle text', `>${link}</a:rPr><a:t>Subtitle text`),
    );
    files[rels] = strToU8(
        strFromU8(relationships).replace(
            '</Relationships>',
            `<Relationship Id="rId2" Type="${OFFICE_REL_NS}/slide" Target="slide2.xml"/></Relationships>`,
        ),
    );

    const pres = openPresentation(zipSync(files));
    const [title, subtitle] = pres.slideAt(0)?.shapes() ?? [];
    const click = title?.hlinkClick();
    const text = subtitle?.textHyperlinks();
    expect(click?.target).toBe('/ppt/slides/slide2.xml');
    expect(text).toMatchObject([
        { trigger: 'click', text: 'Subtitle text', hyperlink: { target: click?.target } },
    ]);
    const target = text?.[0]?.hyperlink.targetSlide();
    expect(target?.slideId).toBe(257);
    expect(target).toBe(click?.targetSlide());
    expect(target).toBe(pres.slideAt(1));
});
