'use strict';

const { spawn } = require('node:child_process');
const path = require('node:path');

const prefix = "Add-Type -AssemblyName System.Security; ";
const input = "[Convert]::FromBase64String([Console]::In.ReadToEnd().Trim())";
const scope = "[System.Security.Cryptography.DataProtectionScope]::CurrentUser";

function protect(method, bytes) {
  const powershell = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  const command = prefix + "$data = " + input + "; $output = [System.Security.Cryptography.ProtectedData]::" +
    method + "($data, $null, " + scope + "); [Console]::Write([Convert]::ToBase64String($output));";
  return new Promise((resolve, reject) => {
    const child = spawn(powershell, ['-NoProfile', '-NoLogo', '-NonInteractive', '-Command',
      "$ErrorActionPreference = 'Stop'; " + command], { windowsHide: true, stdio: ['pipe', 'pipe', 'ignore'] });
    let output = '';
    child.stdout.setEncoding('ascii');
    child.stdout.on('data', chunk => { output += chunk; });
    child.once('error', reject);
    child.stdin.on('error', reject);
    child.once('close', code => {
      if (code || !/^[A-Za-z0-9+/]+={0,2}$/.test(output)) reject(new Error('Windows 用户密钥保护操作失败。'));
      else resolve(Buffer.from(output, 'base64'));
    });
    child.stdin.end(bytes.toString('base64'));
  });
}

module.exports = {
  async wrap(key) { return protect('Protect', key); },
  async unwrap(encrypted) { return protect('Unprotect', encrypted); }
};
