const { spawnSync } = require('node:child_process');
const { existsSync, readdirSync } = require('node:fs');
const { join, resolve } = require('node:path');

const root = resolve(__dirname, '..');
const modules = join(root, 'node_modules');
const installCommand = 'npm ci --include=dev --ignore-scripts=false';

try {
    if (!existsSync(join(modules, 'patch-package', 'package.json'))) {
        throw new Error(`patch-package is required. Run ${installCommand} to include dev dependencies.`);
    }

    const whatsappManifest = join(modules, 'whatsapp-web.js', 'package.json');
    if (!existsSync(whatsappManifest)) {
        throw new Error(`whatsapp-web.js is missing. Run ${installCommand}.`);
    }

    const { version } = require(whatsappManifest);
    const expectedPatch = `whatsapp-web.js+${version}.patch`;
    const patchDir = join(root, 'patches');
    const patches = existsSync(patchDir)
        ? readdirSync(patchDir).filter((name) => name.startsWith('whatsapp-web.js+') && name.endsWith('.patch'))
        : [];

    if (patches.length !== 1 || patches[0] !== expectedPatch) {
        throw new Error(`Expected only patches/${expectedPatch} for whatsapp-web.js ${version}; found ${patches.join(', ') || 'none'}. Restore the matching lockfile and patch.`);
    }

    if (process.argv[2] !== '--before-patch') {
        const result = spawnSync('git', ['apply', '--reverse', '--check', join('patches', expectedPatch)], {
            cwd: root,
            stdio: 'inherit',
        });
        if (result.error) {
            throw new Error(`Could not run Git to verify the patch: ${result.error.message}. Make sure Git is installed and on PATH.`);
        }
        if (result.status !== 0) {
            throw new Error(`The whatsapp-web.js ${version} patch is not applied. Run ${installCommand}.`);
        }
        console.log(`Verified the whatsapp-web.js ${version} patch.`);
    }
} catch (error) {
    console.error(`WSadder install check: ${error.message}`);
    process.exitCode = 1;
}
