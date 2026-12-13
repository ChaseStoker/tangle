import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

// package.json holds the version. The lockfile and the desktop app must carry
// the same one, so a release tag, the installer and the app agree.

const read = (file: string) => JSON.parse(readFileSync(join(__dirname, '../..', file), 'utf8'));

describe('version', () => {
  const { version } = read('package.json');

  it('is a plain semantic version', () => {
    expect(version).toMatch(/^\d+\.\d+\.\d+$/);
  });

  it('matches the lockfile', () => {
    const lock = read('package-lock.json');
    expect(lock.version).toBe(version);
    expect(lock.packages[''].version).toBe(version);
  });

  it('matches the desktop app', () => {
    expect(read('src-tauri/tauri.conf.json').version).toBe(version);
  });
});
