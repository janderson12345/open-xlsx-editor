// The release's version is the same in package.json and both places package-lock.json gives it (the MCP server reads
// package.json for the version it reports, so there's no other copy to keep in step).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

test('package.json and package-lock.json give one version', () => {
  const pkg = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
  const lock = JSON.parse(fs.readFileSync(new URL('../package-lock.json', import.meta.url), 'utf8'));
  assert.match(pkg.version, /^\d+\.\d+\.\d+$/);
  assert.equal(lock.version, pkg.version);
  assert.equal(lock.packages[''].version, pkg.version);
});
