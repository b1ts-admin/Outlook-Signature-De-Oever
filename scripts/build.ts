import { copyFileSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { build, type BuildOptions } from 'esbuild';
import ts from 'typescript';
import { brand } from '../src/domain/brand.ts';
import { signature } from '../src/domain/signature.ts';
import type { Profile } from '../src/domain/profile.ts';
import { manifest, allowlist } from './manifest.ts';
import { settings, localUrl, ensure, validate } from './settings.ts';

const mode = process.argv[2] ?? 'production';
ensure(
  mode === 'production' || mode === 'example' || mode === 'release' || mode === 'development',
  'build mode',
);
const connected = process.argv[3] === '--test-sharepoint';
const testBuild = process.argv[3] === '--test-output' || connected;
const config = testBuild
  ? validate(
      {
        ...JSON.parse(readFileSync('tests/fixture-settings.json', 'utf8')),
        ...(connected
          ? { SHAREPOINT: JSON.parse(readFileSync('tests/fixture-sharepoint.json', 'utf8')) }
          : {}),
      },
      mode,
    )
  : settings(mode);
const base = config.PUBLIC_BASE_URL;
const dist = connected
  ? 'build/test-sharepoint'
  : testBuild
    ? mode === 'development'
      ? 'build/test-development'
      : 'build/test-site'
    : mode === 'example'
      ? 'build/example'
      : 'dist';
const read = (file: string) => readFileSync(file, 'utf8');
const emit = (file: string, value: string) => writeFileSync(join(dist, file), value);

rmSync(dist, { recursive: true, force: true });
for (const folder of ['assets', '.well-known']) mkdirSync(join(dist, folder), { recursive: true });
mkdirSync('build', { recursive: true });
const xml = manifest(config);
emit('manifest.xml', xml);
if (dist === 'dist')
  writeFileSync('build/manifest.dev.xml', manifest({ ...config, PUBLIC_BASE_URL: localUrl }));
if (dist === 'dist' && mode !== 'development') writeFileSync('build/manifest.prod.xml', xml);
emit('.nojekyll', '');
emit(
  '.well-known/microsoft-officeaddins-allowed.json',
  JSON.stringify(allowlist(config), null, 2) + '\n',
);

const assets = [
  'banner-algemeen.png',
  'linkedin.png',
  'instagram.png',
  ...[16, 32, 64, 80, 128, 192].map((size) => `icon-${size}.png`),
];
for (const asset of assets) copyFileSync('assets/' + asset, dist + '/assets/' + asset);
// Keep hosting opt-in. Only explicitly named, small public campaign images are copied.
for (const entry of readdirSync('assets', { withFileTypes: true })) {
  if (!entry.name.startsWith('campaign-')) continue;
  ensure(
    entry.isFile() && /^campaign-[a-z0-9][a-z0-9-]*\.(?:png|jpe?g)$/.test(entry.name),
    'campaign image filename',
  );
  const image = readFileSync('assets/' + entry.name);
  const header = entry.name.endsWith('.png') ? '89504e470d0a1a0a' : 'ffd8ff';
  ensure(
    image.length <= 1024 * 1024 && image.subarray(0, 8).toString('hex').startsWith(header),
    'campaign image content or size',
  );
  writeFileSync(dist + '/assets/' + entry.name, image);
}
copyFileSync(
  'node_modules/@fontsource-variable/montserrat/files/montserrat-latin-wght-normal.woff2',
  dist + '/assets/montserrat.woff2',
);
const licensed = [
  '@azure/msal-browser',
  '@azure/msal-common',
  'base64-js',
  'htmlparser2',
  'entities',
  'domhandler',
  'domutils',
  'domelementtype',
  'dom-serializer',
  '@fontsource-variable/montserrat',
];
emit(
  'licenses.txt',
  licensed.map((name) => name + '\n\n' + read(`node_modules/${name}/LICENSE`)).join('\n\n'),
);

const officeCsp = [
  "default-src 'none'",
  "base-uri 'none'",
  "form-action 'none'",
  "script-src 'self' https://appsforoffice.microsoft.com",
  "style-src 'self' 'unsafe-inline'",
  "font-src 'self'",
  ["img-src 'self' data:", ...config.CAMPAIGN_IMAGE_HOSTS.map((host) => 'https://' + host)].join(' '),
  "connect-src 'self' https://graph.microsoft.com https://login.microsoftonline.com https://appsforoffice.microsoft.com",
  "frame-src 'self' https://login.microsoftonline.com",
].join('; ');
function page(file: string, fields: Record<string, string> = {}) {
  const values: Record<string, string> = {
    BASE: base,
    HELPDESK: config.HELPDESK_EMAIL,
    OFFICE_CSP: officeCsp,
    ...fields,
  };
  return read(file).replace(/{{([A-Z_]+)}}/g, (_, key: string) => {
    const value = values[key];
    ensure(value !== undefined, 'page field ' + key);
    return value;
  });
}

emit('taskpane.html', page('src/taskpane/taskpane.html'));
for (const [file, script] of [
  ['runtime', 'events'],
  ['commands', 'commands'],
  ['auth', 'auth'],
] as const) {
  emit(
    file + '.html',
    page('src/web/office.html', {
      SCRIPT: script + '.js',
      STATUS: file === 'auth' ? '<p id="status" role="status">Aanmelden met je werkaccount…</p>' : '',
    }),
  );
}
emit('redirect.html', page('src/web/redirect.html'));

// Public example only. Relative assets make the support page independently portable.
const example: Profile = {
  name: 'Sam Voorbeeld',
  title: 'Begeleider',
  locations: [
    {
      address: 'De Oever, Voorbeeldstraat 10, 3500 Hasselt',
      mobile: '04•• •• •• ••',
      telephone: '011 •• •• ••',
    },
  ],
  otherAddresses: [],
  otherPhones: [],
  namedContacts: [],
  warnings: [],
};
const external = signature(example, 'external', { ...config, PUBLIC_BASE_URL: './' }).html;
const explanation = '<details><summary>Disclaimer lezen</summary>';
const sample = external
  .replace('<p class="doe-notice">', explanation + '<p class="doe-notice">')
  .replace(brand.disclaimer + '</font></p>', brand.disclaimer + '</font></p></details>');
emit(
  'index.html',
  page('src/web/index.html', {
    EXTERNAL: sample,
    INTERNAL: signature(example, 'internal', config).html,
    STAGING_NOTE: config.configured
      ? ''
      : '<small>De toepassing wordt nog ingesteld. Je kunt het voorbeeld al bekijken.</small>',
  }),
);
for (const file of ['web/base', 'web/support', 'taskpane/taskpane']) {
  copyFileSync('src/' + file + '.css', dist + '/' + file.split('/')[1] + '.css');
}

const options = {
  define: { __SETTINGS__: JSON.stringify(config) },
  outdir: dist,
  bundle: true,
  format: 'iife',
  platform: 'browser',
  target: 'es2017',
  splitting: false,
  sourcemap: false,
  minify: mode !== 'development',
  legalComments: 'none',
  // MSAL has a qualified console call on broker initialization failure.
  pure: ['window.console.log'],
  minifySyntax: true,
  drop: ['console', 'debugger'],
  metafile: true,
  logLevel: 'warning',
} satisfies BuildOptions;
const [result, browser] = await Promise.all([
  build({
    ...options,
    entryPoints: { events: 'src/events/events.ts' },
    inject: ['src/events/codecs.ts'],
  }),
  build({
    ...options,
    entryPoints: {
      taskpane: 'src/taskpane/taskpane.ts',
      commands: 'src/commands/commands.ts',
      auth: 'src/auth/dialog.ts',
      redirect: 'src/auth/redirect.ts',
      support: 'src/web/support.ts',
    },
  }),
]);
for (const file of Object.values({ ...result.metafile.outputs, ...browser.metafile.outputs }))
  ensure(!file.imports.length, 'standalone bundle');
const event = result.metafile.outputs[dist + '/events.js'];
ensure(
  event &&
    !Object.keys(event.inputs).some((path) =>
      /src\/(?:taskpane|web|auth\/(?:fallback|dialog|browser|redirect))/.test(path),
    ),
  'event dependency',
);
// A text search also matches import syntax in SDK comments in development builds.
function checkImports(node: ts.Node): void {
  ensure(node.kind !== ts.SyntaxKind.ImportKeyword, 'event import');
  ts.forEachChild(node, checkImports);
}
checkImports(ts.createSourceFile('events.js', read(dist + '/events.js'), ts.ScriptTarget.Latest));
console.log(`Built ${base} (${mode}). Outlook event bundle: ${event.bytes} bytes.`);
if (!config.configured)
  console.warn(
    'SETUP PENDING: supply public Entra IDs, rebuild and verify before deployment to Microsoft 365.',
  );
if (new URL(base).pathname !== '/')
  console.warn('Project site: the origin-root allowlist must be hosted separately for classic Outlook.');
