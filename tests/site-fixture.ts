import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';

export function buildFixture(): void {
  execFileSync(process.execPath, ['scripts/build.ts', 'release', '--test-output']);
}
export function fixture(file: string): string {
  return readFileSync('build/test-site/' + file, 'utf8');
}
