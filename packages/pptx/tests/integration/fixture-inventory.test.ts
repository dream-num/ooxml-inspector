import { readFileSync, readdirSync } from 'node:fs';
import { expect, it } from 'vitest';

it('lists every presentation exactly once under its source and scenario', () => {
    const root = new URL('../fixtures/', import.meta.url);
    const files = readdirSync(root, { recursive: true, encoding: 'utf8' })
        .filter((name) => /\.(pptx|pptm|potx|potm)$/i.test(name))
        .map((name) => name.replaceAll('\\', '/'));
    const index = readFileSync(new URL('README.md', root), 'utf8');
    const paths: string[] = [];
    let source = '';
    for (const line of index.split(/\r?\n/)) {
        if (line.startsWith('## ')) source = line.split('`')[1] ?? '';
        if (!line.startsWith('| [')) continue;
        const path = line.split('`')[1] ?? '';
        expect(line).toContain(`| [\`${path}\`](./${path}) |`);
        expect(path.split('/')[0]).toBe(source);
        expect(path).toMatch(
            /^(powerpoint-native|powerpoint-resaved|synthetic|third-party)\/[a-z0-9]+(-[a-z0-9]+)*\/[a-z0-9]+(-[a-z0-9]+)*\.(pptx|pptm|potx|potm)$/,
        );
        paths.push(path);
    }
    expect(paths.sort()).toEqual(files.sort());
});
