'use strict';

const byId = id => document.getElementById(id);
let toastTimer;
window.__bzlShowToast = message => {
  const notice = byId('notice');
  notice.textContent = message;
  notice.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { notice.hidden = true; }, 4500);
};
window.__bzlHideAllPages = () => {
  for (const id of ['bzlZijinList', 'bzlZijin']) {
    const section = byId(id);
    if (section) section.hidden = true;
  }
};

const modal = byId('action');
const form = byId('action-form');
const value = byId('action-value');
const repeat = byId('action-repeat');
const file = byId('action-file');
const status = byId('action-status');
const submit = byId('action-submit');
const cancel = byId('action-cancel');
let action;

function present(config) {
  action = config;
  form.reset();
  status.textContent = '';
  byId('action-title').textContent = config.title;
  byId('action-field').querySelector('span').textContent = config.label;
  value.type = config.mode === 'new' ? 'text' : 'password';
  byId('action-file-label').hidden = config.mode !== 'import';
  byId('action-repeat-label').hidden = config.mode !== 'backup';
  submit.textContent = config.mode === 'new' ? '创建' : config.mode === 'backup' ? '保存备份' : '导入';
  modal.showModal();
  value.focus();
}

window.kuanluUi = {
  newAnalysis() { present({ title: '新建资金分析', label: '案件或分析名称', mode: 'new' }); }
};
byId('home').addEventListener('click', () => window.__bzlZijin.showZijinListPage());
byId('import').addEventListener('click', () => present({ title: '导入历史资金分析', label: '迁移包密码', mode: 'import' }));
byId('backup').addEventListener('click', () => present({ title: '备份资金分析', label: '设置备份密码（至少 8 个字符）', mode: 'backup' }));
cancel.addEventListener('click', () => modal.close());
modal.addEventListener('cancel', event => { if (submit.disabled) event.preventDefault(); });
modal.addEventListener('close', () => form.reset());

form.addEventListener('submit', async event => {
  event.preventDefault();
  if (submit.disabled) return;
  const pending = action;
  status.textContent = '';
  submit.disabled = cancel.disabled = true;
  try {
    if (pending.mode === 'new') {
      const name = value.value.trim();
      if (!name) throw new Error('请输入案件或分析名称。');
      const rec = await window.__bzlZijin.create({ name, caseName: name, caseId: 'kuanlu-' + crypto.randomUUID() });
      if (!rec) throw new Error('创建失败，请检查本地存储。');
      modal.close();
      window.__bzlZijin.showZijinPage(rec.id);
    } else if (pending.mode === 'import') {
      const selected = file.files[0];
      if (!selected) throw new Error('请选择迁移包。');
      if (selected.size > 128 * 1024 * 1024 + 128) throw new Error('迁移包超过文件大小上限。');
      const result = await window.kuanlu.importData(await selected.arrayBuffer(), value.value);
      if (!result.ok) throw new Error(result.error);
      // A fresh renderer reloads the independent record store after migration.
      sessionStorage.setItem('kuanluMigrationStatus', '已导入 ' + result.added + ' 份记录，跳过 ' + result.skipped + ' 份同编号记录。');
      window.location.reload();
    } else {
      if (value.value !== repeat.value) throw new Error('两次输入的密码不一致。');
      const result = await window.kuanlu.backup(value.value);
      if (!result.ok && !result.canceled) throw new Error(result.error);
      if (!result.canceled) {
        modal.close();
        window.__bzlShowToast('已备份 ' + result.count + ' 份资金分析。');
      }
    }
  } catch (error) { status.textContent = error.message || String(error); }
  finally { submit.disabled = cancel.disabled = false; }
});

window.__bzlZijin.showZijinListPage();
const migration = sessionStorage.getItem('kuanluMigrationStatus');
if (migration) {
  sessionStorage.removeItem('kuanluMigrationStatus');
  window.__bzlShowToast(migration);
}
