import { readFile, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';
import { minify } from 'vite';
import { transform as minifyCss } from 'lightningcss';

const here = dirname(fileURLToPath(import.meta.url));
const sourcePath = resolve(here, '../apps-script/Web_App.html');
const outputPath = resolve(here, '../apps-script/Web_App_React.html');
const bundlePath = resolve(here, 'dist/renderer.js');
const [source, bundle] = await Promise.all([
  readFile(sourcePath, 'utf8'),
  readFile(bundlePath, 'utf8')
]);
const script = source.match(/<script>([\s\S]*?)<\/script>/);
const style = source.match(/<style>([\s\S]*?)<\/style>/);
if (!script || !style || (source.match(/<script>/g) || []).length !== 1) throw new Error('START portal HTML structure has changed');
if ((source.match(/"__START_BOOT__"/g) || []).length !== 1) throw new Error('Expected one START bootstrap marker');
const sentinel = '__START_BOOT_SENTINEL_4A7F9D__';
const compactScript = await minify('legacy.js', script[1].replace('"__START_BOOT__"', `"${sentinel}"`),
  { compress: true, mangle: false });
if (compactScript.errors.length) throw new Error('Could not minify the compatibility script');
const legacyScript = compactScript.code.replace(/(["'`])__START_BOOT_SENTINEL_4A7F9D__\1/, '"__START_BOOT__"').replace(/<\/script/gi, '<\\/script');
if (!legacyScript.includes('"__START_BOOT__"')) throw new Error('START bootstrap marker was lost during minification');
const compactStyle = minifyCss({ filename: 'portal.css', code: Buffer.from(style[1]), minify: true }).code.toString();
const compact = source.replace(style[0], `<style>${compactStyle}</style>`).replace(script[0], `<script>${legacyScript}</script>`);
const safeBundle = bundle.replace(/<\/script/gi, '<\\/script');
const markerAt = compact.indexOf('<script>');
const body = compact.slice(0, markerAt) + `<script>${safeBundle}</script>\n` + compact.slice(markerAt);
const digest = createHash('sha256').update(source).update(body).digest('hex');
const built = body.slice(0, markerAt) + `<!-- START React build ${digest} -->\n` + body.slice(markerAt);
await writeFile(outputPath, built, 'utf8');
console.log(`Built ${outputPath} (${Math.round(Buffer.byteLength(built) / 1024)} KiB)`);
