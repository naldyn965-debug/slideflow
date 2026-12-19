// Builds tools/e3-e2-manifest.json from a pristine E2 tree: the sha256 of every file, the hash of every line of the one file E3 may touch in a few lines, and the package.json scripts / dependencies.
// Usage: node tools/e3-make-manifest.mjs <E2 project root> > tools/e3-e2-manifest.json      (the manifest shipped with E3 was made from slideflow-E2.zip)
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { LIMITED } from './e3-boundary-check.mjs';
const root = path.resolve(process.argv[2] || '.'); const sha = (b) => createHash('sha256').update(b).digest('hex'); const SKIP = /^(\.git|node_modules|\.github|\.vercel|\.firebase)(\/|$)/;
const walk = (rel = '') => readdirSync(path.join(root, rel)).flatMap((f) => { const r = rel ? `${rel}/${f}` : f; if (SKIP.test(r)) return []; return statSync(path.join(root, r)).isDirectory() ? walk(r) : [r]; });
const files = {}; const lines = {}; for (const p of walk().sort()) { if (p === 'package-lock.json') continue; const b = readFileSync(path.join(root, p)); files[p] = sha(b); if (LIMITED.includes(p)) lines[p] = b.toString('utf8').split('\n').map((l) => sha(Buffer.from(l, 'utf8'))); }
const pkg = JSON.parse(readFileSync(path.join(root, 'package.json'), 'utf8'));
console.log(JSON.stringify({ baseline: 'slideflow-E2', files, lines, package: { scripts: pkg.scripts, dependencies: pkg.dependencies || {}, devDependencies: pkg.devDependencies || {} } }, null, 1));
