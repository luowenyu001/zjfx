'use strict';

const { promises: fs } = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { seal, unseal, validRecords, mergeRecords } = require('./funds-transfer.cjs');
const windowsKey = require('./windows-key.cjs');

async function atomicWrite(file, data) {
  const temporary = file + '.' + crypto.randomUUID() + '.tmp';
  try {
    await fs.writeFile(temporary, data, { flag: 'wx', mode: 0o600 });
    await fs.rename(temporary, file);
  } finally { await fs.rm(temporary, { force: true }); }
}

function createStore(directory, safeStorage, protection) {
  const filename = path.join(directory, 'analyses.enc');
  const keyfile = path.join(directory, 'storage-key.enc');
  let queue = Promise.resolve();
  let key;

  async function localKey(allowCreate) {
    if (key) return key;
    if (!protection && (!safeStorage.isEncryptionAvailable() || safeStorage.getSelectedStorageBackend?.() === 'basic_text')) {
      throw new Error('本机系统密钥库不可用，无法安全读写资金记录。');
    }
    try {
      const encoded = await fs.readFile(keyfile);
      key = protection ? await protection.unwrap(encoded) : Buffer.from(safeStorage.decryptString(encoded), 'hex');
      if (key.length !== 32) { key = undefined; throw new Error('本地加密密钥无效。'); }
    } catch (error) {
      if (error.code !== 'ENOENT' || !allowCreate) throw error;
      const newKey = crypto.randomBytes(32);
      await fs.mkdir(directory, { recursive: true });
      const wrapped = protection ? await protection.wrap(newKey) : safeStorage.encryptString(newKey.toString('hex'));
      await atomicWrite(keyfile, wrapped);
      key = newKey;
    }
    return key;
  }

  async function read() {
    let data;
    try { data = await fs.readFile(filename); }
    catch (error) {
      if (error.code === 'ENOENT') return [];
      throw error;
    }
    return validRecords(unseal(data, await localKey(false), data.subarray(0, 12), 12));
  }

  async function write(records) {
    // An unreadable store must be recovered before accepting replacement writes.
    await read();
    const encrypted = seal(validRecords(records), await localKey(true));
    await atomicWrite(filename, encrypted);
  }

  function exclusive(operation) {
    const pending = queue.then(operation);
    queue = pending.catch(() => {});
    return pending;
  }

  return {
    load: () => exclusive(read),
    save: records => exclusive(() => write(records)),
    import: incoming => exclusive(async () => {
      const result = mergeRecords(await read(), incoming);
      if (result.added) await write(result.records);
      return { added: result.added, skipped: result.skipped };
    })
  };
}

module.exports = { atomicWrite, createStore, windowsKey };
