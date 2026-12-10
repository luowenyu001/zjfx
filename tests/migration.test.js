'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { exportBundle, importBundle, mergeRecords } = require('../lib/funds-transfer.cjs');
const { createStore } = require('../lib/funds-store.cjs');

const safeStorage = {
  isEncryptionAvailable: () => true,
  encryptString: plain => Buffer.from('test-key:' + plain),
  decryptString: encrypted => encrypted.toString().slice(9)
};
const first = { id: 'sample-1', txns: [{ amount: 125 }], sources: [{ id: 'bank' }], upstreamTraces: [{ id:'chain' }] };
const second = { id: 'sample-2', txns: [], sources: [] };

test('password protected migration preserves source rows and trace snapshots', async () => {
  const output = await exportBundle([first], 'synthetic-password');
  assert.ok(!output.includes('upstreamTraces'));
  assert.deepEqual(await importBundle(output, 'synthetic-password'), [first]);
  await assert.rejects(importBundle(output, 'invalid-password'), /无法解密/);
  output[output.length - 1] ^= 1;
  await assert.rejects(importBundle(output, 'synthetic-password'), /无法解密/);
});

test('migration retains existing records and reports duplicate identifiers', () => {
  const result = mergeRecords([first], [{ ...first, name: '覆盖尝试' }, second, second]);
  assert.deepEqual(result, { records: [first, second], added: 1, skipped: 2 });
});

test('local store can reopen encrypted records and does not overwrite data after a key error', async t => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'kuanlu-store-'));
  t.after(() => fs.rm(directory, { recursive: true, force: true }));
  const store = createStore(directory, safeStorage);
  assert.deepEqual(await store.load(), []);
  await store.save([first]);
  const testFile = path.join(directory, 'analyses.enc');
  const original = await fs.readFile(testFile);
  assert.ok(!original.includes('upstreamTraces'));
  const same = createStore(directory, safeStorage);
  assert.deepEqual(await same.load(), [first]);
  assert.deepEqual(await same.import([second, first]), { added: 1, skipped: 1 });
  const before = await fs.readFile(testFile);
  const broken = createStore(directory, { ...safeStorage, decryptString: () => 'ff'.repeat(32) });
  await assert.rejects(broken.save([]));
  assert.deepEqual(await fs.readFile(testFile), before);
});
