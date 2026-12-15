import { createServer } from 'node:https';
import { readFileSync, readdirSync } from 'node:fs';
import { extname } from 'node:path';
import { localUrl } from './settings.ts';

const types: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.woff2': 'font/woff2',
  '.xml': 'application/xml',
  '.txt': 'text/plain; charset=utf-8',
};
const files = new Set(
  readdirSync('dist', { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => (entry.parentPath + '/' + entry.name).replaceAll('\\', '/').replace(/^dist\//, '')),
);
const cert = process.env.LOCAL_PFX
  ? { pfx: readFileSync(process.env.LOCAL_PFX), passphrase: process.env.LOCAL_PFX_PASSWORD ?? '' }
  : { cert: readFileSync('certs/localhost.pem'), key: readFileSync('certs/localhost-key.pem') };

// Development only. Serve generated public files, never project source, credentials or arbitrary paths.
createServer(cert, (request, response) => {
  const file = (request.url ?? '').split('?')[0]?.slice(1) || 'index.html';
  const type = types[extname(file)];
  if (
    request.headers.host !== 'localhost:3000' ||
    !type ||
    !files.has(file) ||
    !['GET', 'HEAD'].includes(request.method ?? '')
  ) {
    response.writeHead(404).end();
    return;
  }
  response.writeHead(200, {
    'Content-Type': type,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
  });
  response.end(request.method === 'HEAD' ? undefined : readFileSync('dist/' + file));
}).listen(3000, 'localhost', () => console.log('Development site: ' + localUrl));
