#!/usr/bin/env node
/**
 * Cross-platform (Windows / macOS / Linux) Tailwind CSS builder for gas_project/Index.html.
 * Usage: node tools/build_css.mjs
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const indexFile = path.join(rootDir, 'gas_project', 'Index.html');
const projectUiFile = path.join(rootDir, 'gas_project', 'ProjectUi.html');
const workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'whale-tw-'));

try {
  const rawIndex = fs.readFileSync(indexFile, 'utf8');
  const markerRegex = /(<!-- TAILWIND:START[^\r\n]*\r?\n)[\s\S]*?( *<!-- TAILWIND:END -->)/;
  if (!markerRegex.test(rawIndex)) {
    throw new Error('TAILWIND:START / TAILWIND:END markers not found in ' + indexFile);
  }

  // Strip old generated CSS before scanning so removed classes drop out cleanly
  const strippedIndex = rawIndex.replace(markerRegex, '$1$2');
  fs.writeFileSync(path.join(workDir, 'Index.html'), strippedIndex, 'utf8');
  if (fs.existsSync(projectUiFile)) {
    fs.copyFileSync(projectUiFile, path.join(workDir, 'ProjectUi.html'));
  }

  const cfgPath = path.join(workDir, 'tailwind.config.js');
  const inCssPath = path.join(workDir, 'in.css');
  const outCssPath = path.join(workDir, 'out.css');

  fs.writeFileSync(cfgPath, "module.exports = { content: ['./*.html'] };\n", 'utf8');
  fs.writeFileSync(inCssPath, '@tailwind base;\n@tailwind components;\n@tailwind utilities;\n', 'utf8');

  const res = spawnSync(
    'npx',
    ['--yes', 'tailwindcss@3.4.17', '-c', 'tailwind.config.js', '-i', 'in.css', '-o', 'out.css', '--minify'],
    { cwd: workDir, stdio: 'inherit', shell: process.platform === 'win32' }
  );
  if (res.status !== 0) {
    throw new Error('Tailwind CLI exited with status ' + res.status);
  }

  const css = fs.readFileSync(outCssPath, 'utf8').trim();
  if (!css || css.includes('<?') || css.includes('?>')) {
    throw new Error('Generated CSS invalid or contains GAS scriptlet tokens');
  }

  const eol = rawIndex.includes('\r\n') ? '\r\n' : '\n';
  const updated = rawIndex.replace(markerRegex, (_, start, end) => `${start}  <style>${css}</style>${eol}${end}`);
  fs.writeFileSync(indexFile, updated, 'utf8');
  console.log(`Tailwind CSS updated (${Math.round(css.length / 1024)} KB) in gas_project/Index.html`);
} finally {
  fs.rmSync(workDir, { recursive: true, force: true });
}
