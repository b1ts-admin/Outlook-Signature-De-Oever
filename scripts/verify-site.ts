import { readFileSync, readdirSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { ensure, hostedUrl } from './settings.ts';

const input = process.argv[2];
ensure(input, 'site URL. Run npm run verify:site -- https://USERNAME.github.io/');
const base = hostedUrl(input);
const project = process.argv.includes('--project');
if (!project)
  ensure(new URL(base).pathname === '/', 'root deployment. Use --project only for the project site.');
const digest = (data: Uint8Array) => createHash('sha256').update(data).digest('hex');
const formats: Record<string, RegExp> = {
  js: /javascript/,
  html: /text\/html/,
  json: /application\/json/,
  xml: /xml/,
  png: /image\/png/,
  jpg: /image\/jpeg/,
  jpeg: /image\/jpeg/,
  css: /text\/css/,
};
const files = readdirSync('dist', { recursive: true, withFileTypes: true })
  .filter((entry) => entry.isFile() && entry.name !== '.nojekyll')
  .map((entry) => (entry.parentPath + '/' + entry.name).replaceAll('\\', '/').replace(/^dist\//, ''));
async function verify(file: string) {
  const path = file === 'index.html' ? '' : file;
  const response = await fetch(base + path, { redirect: 'error', signal: AbortSignal.timeout(20_000) });
  ensure(response.status === 200, file + ' (HTTP ' + response.status + ')');
  const expected = formats[file.split('.').pop() ?? ''];
  if (expected)
    ensure(expected.test(response.headers.get('content-type') ?? ''), file + ' content type');
  const bytes = new Uint8Array(await response.arrayBuffer());
  ensure(digest(bytes) === digest(readFileSync('dist/' + file)), file + ' content, possibly stale');
  if (file.endsWith('allowed.json')) {
    const parsed: unknown = JSON.parse(new TextDecoder().decode(bytes));
    const active = readFileSync('dist/manifest.xml', 'utf8').includes('<LaunchEvents>');
    ensure(
      JSON.stringify(parsed) === JSON.stringify({ allowed: active ? [base + 'events.js'] : [] }),
      'event allowlist',
    );
  }
}
for (let offset = 0; offset < files.length; offset += 4)
  await Promise.all(files.slice(offset, offset + 4).map(verify));
console.log(`Verified ${files.length} deployed files at ${base} against dist.`);
if (project && new URL(base).pathname !== '/')
  console.warn('The project allowlist does not cover the classic Outlook origin-root requirement.');
