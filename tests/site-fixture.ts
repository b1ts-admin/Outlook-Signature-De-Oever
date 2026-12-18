import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';

export function buildFixture(connected = false): void {
  execFileSync(process.execPath, [
    'scripts/build.ts',
    'release',
    connected ? '--test-sharepoint' : '--test-output',
  ]);
}
export function fixture(file: string, connected = false): string {
  return readFileSync((connected ? 'build/test-sharepoint/' : 'build/test-site/') + file, 'utf8');
}
