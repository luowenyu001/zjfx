'use strict';

const crypto = require('node:crypto');
const { promisify } = require('node:util');
const scrypt = promisify(crypto.scrypt);
const magic = Buffer.from('KUANLU01');
const maxBytes = 128 * 1024 * 1024;
const headerBytes = magic.length + 16 + 12;
const tagBytes = 16;

function validRecords(records) {
  if (!Array.isArray(records) || !records.every(record => record && typeof record.id === 'string' &&
      record.id.length > 0 && Array.isArray(record.txns) && Array.isArray(record.sources))) {
    throw new Error('资金分析数据结构不正确。');
  }
  return records;
}

function passwordBytes(password) {
  if (typeof password !== 'string' || password.length < 8 || password.length > 256) {
    throw new Error('迁移密码须为 8 至 256 个字符。');
  }
  return password;
}

function seal(value, key, iv = crypto.randomBytes(12), header = iv) {
  const data = Buffer.from(JSON.stringify(value));
  if (data.length > maxBytes) throw new Error('资金数据超过当前文件大小上限。');
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  cipher.setAAD(header);
  return Buffer.concat([header, cipher.update(data), cipher.final(), cipher.getAuthTag()]);
}

function unseal(data, key, iv, headerSize) {
  if (data.length <= headerSize + tagBytes || data.length > maxBytes + headerSize + tagBytes) {
    throw new Error('资金数据文件大小不正确。');
  }
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv);
  decipher.setAAD(data.subarray(0, headerSize));
  decipher.setAuthTag(data.subarray(data.length - tagBytes));
  return JSON.parse(Buffer.concat([
    decipher.update(data.subarray(headerSize, data.length - tagBytes)), decipher.final()
  ]).toString('utf8'));
}

async function exportBundle(records, password) {
  validRecords(records);
  const salt = crypto.randomBytes(16);
  const iv = crypto.randomBytes(12);
  const key = await scrypt(passwordBytes(password), salt, 32);
  try {
    return seal(records, key, iv, Buffer.concat([magic, salt, iv]));
  } finally { key.fill(0); }
}

async function importBundle(data, password) {
  if (!data.subarray(0, magic.length).equals(magic) || data.length <= headerBytes + tagBytes ||
      data.length > maxBytes + headerBytes + tagBytes) throw new Error('不是有效的款路迁移包。');
  const key = await scrypt(passwordBytes(password), data.subarray(magic.length, magic.length + 16), 32);
  try {
    return validRecords(unseal(data, key, data.subarray(headerBytes - 12, headerBytes), headerBytes));
  } catch {
    throw new Error('无法解密迁移包，请核对密码和文件完整性。');
  } finally { key.fill(0); }
}

function mergeRecords(current, incoming) {
  const existing = new Set(current.map(record => record.id));
  const added = [];
  let skipped = 0;
  validRecords(incoming).forEach(record => {
    if (existing.has(record.id)) { skipped++; return; }
    existing.add(record.id);
    added.push(record);
  });
  return { records: current.concat(added), added: added.length, skipped };
}

module.exports = { maxBytes, validRecords, seal, unseal, exportBundle, importBundle, mergeRecords };
