import { execFileSync } from 'node:child_process';
import { appendFileSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { relative, resolve } from 'node:path';

const STABLE_OR_PRERELEASE_RE =
    /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-(alpha|beta|rc)\.[0-9A-Za-z.-]+)?$/u;
const INSIDERS_RE = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)-insiders\.[0-9A-Za-z.-]+$/u;
const DEV_RE = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)-dev\.[0-9A-Za-z.-]+$/u;

function fail(message) {
    console.error(message);
    process.exit(1);
}

function readJson(filePath) {
    return JSON.parse(readFileSync(filePath, 'utf8'));
}

function discoverPublicWorkspaceDirs() {
    const workspacePkgs = JSON.parse(
        execFileSync('pnpm', ['m', 'ls', '--json', '--depth', '-1'], { encoding: 'utf8' }),
    );
    const dirs = workspacePkgs
        .filter((pkg) => pkg.private !== true)
        .map((pkg) => relative(process.cwd(), pkg.path).replace(/\\/gu, '/') || '.');
    if (dirs.length === 0) {
        fail('No non-private workspace packages discovered from pnpm-workspace.yaml.');
    }
    return dirs;
}

function sanitizeSegment(raw) {
    const cleaned = String(raw || '')
        .toLowerCase()
        .replace(/[^0-9a-z-]+/gu, '-')
        .replace(/^-+|-+$/gu, '')
        .slice(0, 24);
    return cleaned || 'branch';
}

function deriveVersion(baseVersion, channel, refName, sha) {
    const core = baseVersion.replace(/-.+$/u, '');
    const shortSha = (sha || '0000000').slice(0, 7);
    if (channel === 'insiders') {
        const now = new Date();
        const ymd = [
            now.getUTCFullYear(),
            String(now.getUTCMonth() + 1).padStart(2, '0'),
            String(now.getUTCDate()).padStart(2, '0'),
        ].join('');
        return `${core}-insiders.${ymd}-${shortSha}`;
    }
    const branchSlug = sanitizeSegment(refName);
    return `${core}-dev.${branchSlug}-${shortSha}`;
}

function resolveTargetVersion(dirs, channel, override, refName, sha) {
    const versions = dirs.map((dir) => {
        const pkg = readJson(resolve(dir, 'package.json'));
        if (typeof pkg.version !== 'string' || !pkg.version) {
            fail(`Package in ${dir} is missing a valid version.`);
        }
        return pkg.version;
    });
    const unique = new Set(versions);
    if (unique.size !== 1) {
        fail(`Workspace packages have mismatched versions: ${[...unique].join(', ')}.`);
    }
    const currentVersion = versions[0];
    const trimmedOverride = (override || '').trim();

    if (channel === 'candidate') {
        if (trimmedOverride) {
            fail('version_override is not allowed in candidate channel.');
        }
        if (!STABLE_OR_PRERELEASE_RE.test(currentVersion)) {
            fail(`Workspace version "${currentVersion}" is not a promotable candidate SemVer.`);
        }
        return currentVersion;
    }

    if (channel === 'insiders') {
        const target = trimmedOverride || deriveVersion(currentVersion, 'insiders', refName, sha);
        if (!INSIDERS_RE.test(target)) {
            fail(`Insiders version must match X.Y.Z-insiders.<suffix>, got "${target}".`);
        }
        return target;
    }

    if (channel === 'dev') {
        const target = trimmedOverride || deriveVersion(currentVersion, 'dev', refName, sha);
        if (!DEV_RE.test(target)) {
            fail(`Dev version must match X.Y.Z-dev.<suffix>, got "${target}".`);
        }
        return target;
    }

    fail(`Unsupported channel "${channel}".`);
}

function main() {
    const channel = String(process.env.RELEASE_CHANNEL || '').trim();
    const override = String(process.env.RELEASE_VERSION_OVERRIDE || '').trim();
    const baseBranch = process.env.BASE_BRANCH || 'main';
    const refName = process.env.GITHUB_REF_NAME || '';
    const sha = process.env.GITHUB_SHA || '';
    const outputFile = process.env.GITHUB_OUTPUT || '';

    if (!['candidate', 'insiders', 'dev'].includes(channel)) {
        fail(`Unsupported release channel: "${channel}".`);
    }
    if (refName) {
        if (channel === 'candidate' && refName !== baseBranch && !refName.startsWith('release/')) {
            fail(`candidate channel must run from ${baseBranch} or release/*, got ${refName}.`);
        }
        if (channel === 'insiders' && refName !== baseBranch) {
            fail(`insiders channel must run from ${baseBranch}, got ${refName}.`);
        }
        if (channel === 'dev' && refName === baseBranch) {
            fail(`dev channel must run from a non-${baseBranch} branch.`);
        }
    }

    const dirs = discoverPublicWorkspaceDirs();
    const targetVersion = resolveTargetVersion(dirs, channel, override, refName, sha);

    const outDir = resolve('.release/tarballs');
    rmSync(outDir, { recursive: true, force: true });
    mkdirSync(outDir, { recursive: true });

    const originals = new Map();
    try {
        if (channel !== 'candidate') {
            for (const dir of dirs) {
                const pkgPath = resolve(dir, 'package.json');
                const raw = readFileSync(pkgPath, 'utf8');
                originals.set(pkgPath, raw);
                const pkg = JSON.parse(raw);
                pkg.version = targetVersion;
                writeFileSync(pkgPath, `${JSON.stringify(pkg, null, 4)}\n`, 'utf8');
            }
        }

        for (const dir of dirs) {
            execFileSync('pnpm', ['pack', '--pack-destination', outDir], {
                cwd: resolve(dir),
                stdio: 'inherit',
            });
        }
    } finally {
        for (const [pkgPath, raw] of originals.entries()) {
            writeFileSync(pkgPath, raw, 'utf8');
        }
    }

    if (outputFile) {
        appendFileSync(outputFile, `version=${targetVersion}\n`, 'utf8');
    }
}

main();
