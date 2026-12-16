import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative, resolve } from 'node:path';

const EXPECTED_REPO_URL = 'git+https://github.com/dream-num/ooxml-inspector.git';
const FORBIDDEN_PUBLIC_STRINGS = [
    'insider-npm-registry.univer.work',
    'dream-num/release-standards',
    'dream-num/insider-npm-registry',
];
const FORBIDDEN_TARBALL_PATTERNS = [
    /^package\/docs\//u,
    /^package\/tests?\//u,
    /\.(test|spec)\.[cm]?[jt]sx?$/u,
    /\.(png|jpe?g|gif|webp)$/iu,
];

const errors = [];

function recordError(message) {
    errors.push(message);
}

function readJson(filePath) {
    return JSON.parse(readFileSync(filePath, 'utf8'));
}

function collectExportTargets(exportsField) {
    const targets = [];
    function visit(node) {
        if (typeof node === 'string') {
            targets.push(node);
            return;
        }
        if (node && typeof node === 'object') {
            for (const value of Object.values(node)) {
                visit(value);
            }
        }
    }
    visit(exportsField);
    return targets;
}

function checkPublicDocs(files) {
    for (const relPath of files) {
        const absPath = resolve(relPath);
        if (!existsSync(absPath)) continue;
        const content = readFileSync(absPath, 'utf8');
        for (const forbidden of FORBIDDEN_PUBLIC_STRINGS) {
            if (content.includes(forbidden)) {
                recordError(
                    `Public doc "${relPath}" contains forbidden internal reference "${forbidden}".`,
                );
            }
        }
    }
}

function checkPackageMetadataAndTarball(dir, tmpRoot) {
    const pkgPath = resolve(dir, 'package.json');
    const pkg = readJson(pkgPath);

    if (!pkg.name || typeof pkg.name !== 'string') {
        recordError(`${dir}: missing valid "name".`);
    }
    if (!pkg.version || typeof pkg.version !== 'string') {
        recordError(`${dir}: missing valid "version".`);
    }
    if (!pkg.description || typeof pkg.description !== 'string') {
        recordError(`${dir}: missing "description".`);
    }
    if (!pkg.license || typeof pkg.license !== 'string') {
        recordError(`${dir}: missing "license".`);
    }
    if (typeof pkg.sideEffects !== 'boolean') {
        recordError(`${dir}: must explicitly declare boolean "sideEffects".`);
    }
    if (pkg.publishConfig?.access !== 'public') {
        recordError(`${dir}: publishConfig.access must be "public".`);
    }
    if (pkg.publishConfig?.registry) {
        recordError(`${dir}: publishConfig.registry must not be hardcoded in package.json.`);
    }
    if (
        pkg.repository?.type !== 'git' ||
        pkg.repository?.url !== EXPECTED_REPO_URL ||
        pkg.repository?.directory !== dir
    ) {
        recordError(
            `${dir}: repository must be { type: "git", url: "${EXPECTED_REPO_URL}", directory: "${dir}" } for npm OIDC provenance.`,
        );
    }

    const exportTargets = collectExportTargets(pkg.exports);
    if (exportTargets.length === 0) {
        recordError(`${dir}: missing "exports" entries.`);
    }
    for (const target of exportTargets) {
        const targetPath = resolve(dir, target);
        if (!existsSync(targetPath)) {
            recordError(
                `${dir}: export target "${target}" does not exist on disk (run pnpm build first).`,
            );
        }
    }

    const packDir = join(tmpRoot, dir.replace(/\//gu, '__'));
    execFileSync('pnpm', ['pack', '--pack-destination', packDir], {
        cwd: resolve(dir),
        stdio: 'pipe',
    });

    const tarballs = readdirSync(packDir).filter((name) => name.endsWith('.tgz'));
    if (tarballs.length !== 1) {
        recordError(`${dir}: expected exactly 1 tarball from pnpm pack, found ${tarballs.length}.`);
        return;
    }

    const tarballPath = join(packDir, tarballs[0]);
    const entries = execFileSync('tar', ['-tzf', tarballPath], { encoding: 'utf8' })
        .split('\n')
        .map((line) => line.trim())
        .filter(Boolean);
    const entrySet = new Set(entries);

    for (const target of exportTargets) {
        const normalized = `package/${target.replace(/^\.\//u, '')}`;
        if (!entrySet.has(normalized)) {
            recordError(`${dir}: tarball is missing exported file "${normalized}".`);
        }
    }

    for (const entry of entries) {
        for (const pattern of FORBIDDEN_TARBALL_PATTERNS) {
            if (pattern.test(entry)) {
                recordError(`${dir}: tarball contains forbidden file "${entry}".`);
            }
        }
    }

    const packedPkgRaw = execFileSync('tar', ['-xOf', tarballPath, 'package/package.json'], {
        encoding: 'utf8',
    });
    const packedPkg = JSON.parse(packedPkgRaw);
    for (const depField of ['dependencies', 'optionalDependencies', 'peerDependencies']) {
        const deps = packedPkg[depField] || {};
        for (const [depName, spec] of Object.entries(deps)) {
            if (typeof spec === 'string' && spec.startsWith('workspace:')) {
                recordError(
                    `${dir}: packed ${depField}.${depName} still contains unresolved "${spec}".`,
                );
            }
        }
    }

    checkPublicDocs([`${dir}/README.md`, `${dir}/README.zh-CN.md`]);
}

function main() {
    const units = readJson(resolve('.github/release-units.json'));
    const assigned = new Set(Object.values(units).flat());

    const workspacePkgs = JSON.parse(
        execFileSync('pnpm', ['m', 'ls', '--json', '--depth', '-1'], { encoding: 'utf8' }),
    );
    const publicDirs = workspacePkgs
        .filter((pkg) => pkg.private !== true)
        .map((pkg) => relative(process.cwd(), pkg.path).replace(/\\/gu, '/') || '.');
    const publicDirSet = new Set(publicDirs);

    const missingFromUnits = publicDirs.filter((dir) => !assigned.has(dir));
    if (missingFromUnits.length > 0) {
        recordError(
            `Unassigned public package(s) missing from .github/release-units.json: ${missingFromUnits.join(', ')}`,
        );
    }

    for (const [unitKey, dirs] of Object.entries(units)) {
        const versions = new Set();
        for (const dir of dirs) {
            if (!publicDirSet.has(dir)) {
                recordError(
                    `Release unit "${unitKey}" lists "${dir}", which is not a public workspace package.`,
                );
                continue;
            }
            const pkg = readJson(resolve(dir, 'package.json'));
            versions.add(pkg.version);
        }
        if (versions.size > 1) {
            recordError(
                `Release unit "${unitKey}" has mismatched package versions: ${[...versions].join(', ')}.`,
            );
        }
    }

    checkPublicDocs(['README.md', 'README.zh-CN.md', 'docs/release.md']);

    const tmpRoot = mkdtempSync(join(tmpdir(), 'ooxml-inspector-pack-check-'));
    try {
        for (const dir of publicDirs) {
            checkPackageMetadataAndTarball(dir, tmpRoot);
        }
    } finally {
        rmSync(tmpRoot, { recursive: true, force: true });
    }

    if (errors.length > 0) {
        console.error('Release readiness check failed:');
        for (const err of errors) {
            console.error(`  - ${err}`);
        }
        process.exit(1);
    }

    console.log(`Release readiness check passed for ${publicDirs.length} public packages.`);
}

main();
