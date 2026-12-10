'use strict';

const fs = require('node:fs');
const path = require('node:path');
const project = path.resolve(__dirname, '..');
const runtime = process.argv[2] ? path.resolve(process.argv[2]) : path.dirname(require('electron'));
const dependencies = process.argv[3] ? path.resolve(process.argv[3]) : path.join(project, 'node_modules');
const output = process.argv[4] ? path.resolve(process.argv[4]) : path.join(project, 'dist/kuanlu-0.1.0-win-x64');
const electron = ['electron.exe', 'app-electron.exe'].find(file => fs.existsSync(path.join(runtime, file)));
if (!electron) throw new Error('未找到 Windows Electron 运行时。');
if (fs.existsSync(output)) throw new Error('输出目录已存在，请指定一个空闲路径。');
const contents = path.join(output, 'resources/app');
fs.mkdirSync(contents, { recursive: true });
for (const name of fs.readdirSync(runtime)) {
  if (name === 'resources') continue;
  fs.cpSync(path.join(runtime, name), path.join(output, name === electron ? 'Kuanlu.exe' : name), { recursive: true });
}
for (const name of ['package.json', 'main.cjs', 'preload.cjs', 'index.html', 'renderer.js', 'kuanlu.css',
  'app.css', 'theme-v4.css', 'lib', 'vendor', 'notices']) {
  fs.cpSync(path.join(project, name), path.join(contents, name), { recursive: true });
}
for (const name of ['onnxruntime-node', 'onnxruntime-common']) {
  fs.cpSync(path.join(dependencies, name), path.join(contents, 'node_modules', name), { recursive: true });
}
console.log(path.join(output, 'Kuanlu.exe'));
