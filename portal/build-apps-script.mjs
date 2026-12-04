import { readFile, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const sourcePath = resolve(here, '../apps-script/Web_App.html');
const outputPath = resolve(here, '../apps-script/Web_App_React.html');
const bundlePath = resolve(here, 'dist/renderer.js');
const [source, bundle] = await Promise.all([
  readFile(sourcePath, 'utf8'),
  readFile(bundlePath, 'utf8')
]);
const marker = /<script>\r?\n\/\/ doGet replaces this single JSON marker before serving the page\./;
if (!marker.test(source)) throw new Error('START portal script marker has changed');
if ((source.match(/"__START_BOOT__"/g) || []).length !== 1) throw new Error('Expected one START bootstrap marker');
const safeBundle = bundle.replace(/<\/script/gi, '<\\/script');
const digest = createHash('sha256').update(source).update(safeBundle).digest('hex');
const built = source.replace(marker, match =>
  `<!-- START React build ${digest} -->\n<script>${safeBundle}</script>\n${match}`);
await writeFile(outputPath, built, 'utf8');
console.log(`Built ${outputPath} (${Math.round(Buffer.byteLength(built) / 1024)} KiB)`);
