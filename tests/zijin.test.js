const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const LIB_DIR = path.resolve(__dirname, '../lib');

function loadZijinSandbox() {
  const store = new Map();
  const ctx = {
    console,
    setTimeout,
    clearTimeout,
    URL,
    TextDecoder,
    TextEncoder,
    Uint8Array,
    DataView,
    ArrayBuffer,
    Promise,
    Date,
    Math,
    JSON,
    RegExp,
    Map,
    Set,
    document: {
      getElementById: () => null,
      querySelector: () => null,
      querySelectorAll: () => [],
      createElement: () => ({ style: {}, classList: { add() {}, remove() {}, toggle() {} }, appendChild() {}, addEventListener() {} }),
      addEventListener: () => {},
    },
    localStorage: {
      getItem: (k) => (store.has(k) ? store.get(k) : null),
      setItem: (k, v) => store.set(k, String(v)),
      removeItem: (k) => store.delete(k),
    },
    navigator: {},
    XLSX: require('../vendor/xlsx.full.min.js'),
  };
  ctx.window = ctx;
  ctx.globalThis = ctx;
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(LIB_DIR, 'bzl-zijin.js'), 'utf8'), ctx, { filename: 'bzl-zijin.js' });
  return ctx.__bzlZijin;
}

const zj = loadZijinSandbox();

test('bzl-zijin: parseAmount and parseDate normalize common bank statement formats', () => {
  assert.equal(zj.parseAmount('1,234.50'), 1234.5);
  assert.equal(zj.parseAmount('￥-88.00'), -88);
  assert.ok(zj.parseDate('2026-12-01 09:15:00'));
});

test('bzl-zijin: analyze computes summary totals accurately on sample transactions', () => {
  const rec = {
    id: 'rec-1',
    name: '测试分析',
    threshold: 10000,
    txns: [
      { id: 't1', date: '2026-12-01', time: '09:00:00', dir: 'in', amount: 50000, counterparty: '甲公司', account: '主账号A', note: '货款' },
      { id: 't2', date: '2026-12-01', time: '09:10:00', dir: 'out', amount: 48000, counterparty: '乙个人', account: '主账号A', note: '转账' },
    ],
  };
  const summary = zj.analyze(rec);
  assert.ok(summary && typeof summary === 'object');
  assert.equal(summary.inTotal || summary.totalIn || summary.inSum, 50000);
});

test('bzl-zijin: billRowsToCsv should neutralize Excel/WPS formula injection payloads', () => {
  const csv = zj.billRowsToCsv([
    {
      date: '2026-12-01',
      time: '10:00:00',
      dir: 'out',
      amount: 100,
      counterparty: "=CMD|' /C calc'!A0",
      note: '+SUM(1,1)',
    },
  ]);
  // 含公式前缀的外部字符串必须前置单引号或做安全中和，不能直接以 =CMD 开头
  assert.ok(
    !csv.includes('"=CMD') && !csv.includes(',=CMD'),
    `CSV output is vulnerable to formula injection: ${csv}`
  );
});

test('bzl-zijin: multi-account turnover counts all matching pairs and caps evidence in order', () => {
  const txns = Array.from({ length: 48 }, (_, i) => ({
    date: '2026-12-01',
    time: i === 0 ? '08:00:00' : '10:00:00',
    dir: i % 2 ? 'out' : 'in',
    amount: 100 + i,
    counterparty: '合成测试对象',
    account: i % 2 ? 'T-002' : 'T 001',
    fileLine: i + 1,
  }));
  txns.push({ ...txns[1], time: '10:00:01', fileLine: 49 });
  const rule = zj.analyzeAnomalies({ id: 'turnover', txns, settings: { rule7WindowH: 2 } }).rules[6];
  assert.equal(rule.hits.length, 1);
  assert.match(rule.hits[0].detail, /599 对进出/);
  assert.equal(rule.hits[0].txns.length, 50);
  assert.equal(rule.hits[0].txns[0].fileLine, 1);
  assert.equal(rule.hits[0].txns[47].fileLine, 48);
  assert.equal(rule.hits[0].txns[48].fileLine, 2);
  assert.equal(rule.hits[0].txns[49].fileLine, 3);
});

test('bzl-zijin: upstream follows only the payer’s statement and keeps row provenance', () => {
  const credit = (source, account, time, fileLine, amount = 100) => ({
    source, account, time, fileLine, amount, date: '2026-12-01', dir: 'in', counterparty: account
  });
  const selected = credit('b', 'a-0001', '12:00:00', 7);
  const incoming = credit('a', 'C0001', '11:00:00', 22);
  const earliest = credit('c', 'D0001', '10:00:00', 31);
  const sources = [
    { id: 'b', ownerAccount: 'B0001', fileName: 'B.csv' },
    { id: 'a', ownerAccount: 'A0001', fileName: 'A.csv' },
    { id: 'c', ownerAccount: 'C0001', fileName: 'C.csv' },
    { id: 'p', ownerAccount: 'P0001', fileName: 'unrelated.csv' },
  ];
  const rec = {
    sources,
    txns: [selected, incoming, earliest, credit('p', 'E0001', '11:59:00', 1), credit('a', 'F0001', '11:30:00', 1, 99.99)],
  };
  const result = zj.traceUpstream(rec, selected);
  assert.equal(result.stop, 'missing-statement');
  assert.equal(result.account, 'D0001');
  assert.equal(result.steps.map(step => step.payer).join(','), 'A0001,C0001,D0001');
  assert.equal(result.steps[1].evidence.fileName, 'A.csv');
  assert.equal(result.steps[1].evidence.fileLine, 22);
  assert.equal(zj.traceUpstream(rec, { ...selected, account: '****0001' }).stop, 'missing-counterparty');
  const debit = { ...selected, dir: 'out', source: 'a', account: 'B0001' };
  assert.equal(zj.traceUpstream(rec, debit).steps[1].payer, 'C0001');
  assert.equal(zj.traceUpstream(rec, { ...debit, source: 'unassigned' }).stop, 'missing-owner');
  assert.equal(zj.traceUpstream({...rec, settings: {chainMaxLayers: 2}}, selected).stop, 'depth-limit');
  rec.txns.push(credit('a', 'F0001', '11:45:00', 23));
  const ambiguous = zj.traceUpstream(rec, selected);
  assert.equal(ambiguous.stop, 'ambiguous');
  assert.equal(ambiguous.steps.length, 1);
  assert.equal(ambiguous.candidates[0].account, 'F0001');
  assert.equal(ambiguous.candidateCount, 2);
  rec.txns.pop();
  rec.txns.push(credit('a', 'F0001', '', 24));
  assert.equal(zj.traceUpstream(rec, selected).undatedCount, 1);
  rec.txns.pop();
  rec.txns.push(credit('a', 'F0001', '12:00:00', 25));
  assert.equal(zj.traceUpstream(rec, selected).stop, 'ambiguous');
});

test('bzl-zijin: owned statement imports deduplicate within the same account', async () => {
  const rec = { id: 'owned-import', txns: [], sources: [] };
  const parsed = { txns: [{ date: '2026-12-01', time: '12:00:00', counterparty: 'P0001', dir: 'in', amount: 100 }] };
  const add = ownerAccount => zj.importTxns(rec, 'bank', ownerAccount + '.csv', parsed, { ownerAccount, skipSave: true });
  assert.equal((await add('B-0001')).added, 1);
  assert.equal((await add('A0001')).added, 1);
  assert.equal((await add('B 0001')).dupExact, 1);
  assert.equal(rec.sources.map(source => source.ownerAccount).join(','), 'B0001,A0001');
  const saved = await zj.save(rec);
  assert.equal(saved.sources.map(source => source.ownerAccount).join(','), 'B0001,A0001');
});

test('bzl-zijin: reciprocal statement matching prefers shared references and flags ambiguous or conflicting records', () => {
  const sources = ['A', 'B', 'C'].map(id => ({id, ownerAccount: id + '0001', fileName: id + '.csv'}));
  const credit = {source:'B', account:'A0001', dir:'in', amount:100, date:'2026-12-01',
    time:'10:00:00', fileLine:2, reference:'REF-0001'};
  const debit = {...credit, source:'A', account:'B0001', dir:'out', time:'09:59:00', fileLine:3};
  const near = {...debit, reference:'', fileLine:4};
  const unrelated = {...debit, source:'C'};
  const pair = (start, ...rows) => zj.traceUpstream({sources,txns:[start,...rows]},start).steps[0].pair;
  assert.equal(pair(credit,debit,near,unrelated).status,'reference');
  assert.equal(pair(debit,credit).matches[0].fileLine,2);
  assert.equal(pair(credit,near).status,'time');
  assert.equal(pair(credit,near,{...near,fileLine:5}).status,'ambiguous');
  assert.equal(pair(credit,near,{...credit,reference:'',fileLine:5}).status,'ambiguous');
  assert.equal(pair(credit,{...debit,reference:'REF-9999'}).status,'conflict');
  assert.equal(pair(credit,{...near,time:'09:57:59'},unrelated).status,'single');
  assert.equal(pair(credit,{...debit,amount:99.99}).status,'single');
});

test('bzl-zijin: CSV import preserves transferable references and chooses accounts by direction', async () => {
  const body = '交易时间,收支,金额,交易对方,付款方账号,收款方账号,交易流水号\n' +
    '2026-12-01 10:00:00,收入,100,合成甲,A0001,B0001,REF-0001\n' +
    '2026-12-01 10:00:00,收入,100,合成甲,A0001,B0001,REF-0002\n' +
    '2026-12-01 10:00:00,支出,100,合成丙,B0001,C0001,REF-0003';
  const parsed = zj.parseBillText(body,'bank','测试.csv');
  assert.equal(parsed.txns.map(t => t.account).join(','),'A0001,A0001,C0001');
  const rec={id:'refs-import',sources:[],txns:[]};
  const result=await zj.importTxns(rec,'bank','测试.csv',parsed,{ownerAccount:'B0001',skipSave:true});
  assert.equal(result.added,3);
  const saved=await zj.save(rec);
  assert.equal(saved.txns.map(t=>t.reference).join(','),'REF-0001,REF-0002,REF-0003');
  const second=await zj.importTxns(rec,'bank','重复测试.csv',parsed,{ownerAccount:'B0001',skipSave:true});
  assert.equal(second.dupExact,3);
});

test('bzl-zijin: buildPdfHtml escapes XSS payload in anomaly/record fields', () => {
  const payload = "'><img src=x onerror=window.__xss=1>";
  const rec = {
    id: 'rec-xss',
    name: payload,
    threshold: 10000,
    txns: [
      { id: 't1', date: '2026-12-01', time: '09:00:00', dir: 'in', amount: 20000, counterparty: payload, account: '主账号', note: payload },
    ],
  };
  const html = zj.buildPdfHtml(rec, {});
  assert.equal(typeof html, 'string');
  assert.ok(!html.includes('<img src=x onerror='), 'Unescaped HTML tag found in PDF output');
  assert.ok(!html.includes("'><img"), 'Unescaped single-quote attribute breakout found');
});

test('upstream keeps composite transfers and explicit fees as sourced candidates and saves a resumable snapshot', async () => {
  const sources = [{id:'a', ownerAccount:'A0001', fileName:'合成账单.csv'}];
  const txn = (dir, amount, time, fileLine, note = '') => ({
    source:'a', dir, amount, date:'2026-12-01', time, fileLine, account:'B0001', note
  });
  const root = txn('out', 100, '11:00:00', 9);
  const rec = {id:'upstream-composite', sources, txns:[
    root, txn('in', 40, '10:30:00', 2), txn('in', 60, '10:35:00', 3),
    txn('in', 140, '10:45:00', 4), txn('out', 40, '10:55:00', 5),
    txn('in', 101, '10:50:00', 6), txn('out', 1, '11:01:00', 10, '交易手续费'),
    txn('in', 103, '10:51:00', 7), txn('out', 3, '11:01:00', 11, '普通支付')
  ]};
  const result = zj.traceUpstream(rec, root);
  assert.equal(result.steps.length, 1);
  assert.equal(result.stop, 'no-match');
  assert.ok(result.combinations.some(g => g.type === '合并入账' && g.txns.map(t => t.fileLine).sort().join() === '2,3'));
  assert.ok(result.combinations.some(g => g.type === '拆分转账' && g.txns.map(t => t.fileLine).join() === '4,5'));
  assert.ok(result.combinations.some(g => g.type === '手续费差额' && g.txns.map(t => t.fileLine).join() === '6,10'));
  assert.equal(result.combinations.some(g => g.type === '手续费差额' && g.txns.some(t => t.fileLine === 11)), false);
  const trace = zj.snapshotUpstream(rec, { startKey:'root-test', options:{selections:new Map([['a','b']])} }, result, '缺少部分账单');
  await zj.save({ ...rec, upstreamTraces:[trace] }, true);
  const saved = (await zj.get(rec.id)).upstreamTraces[0];
  assert.equal(saved.startKey, 'root-test');
  assert.equal(new Map(saved.selections).get('a'), 'b');
  assert.equal(saved.rows[0][8], '合成账单.csv 第 9 行');
  assert.ok(saved.rows.some(row => row[0].includes('手续费差额') && row[8].endsWith('第 10 行')));
});

test('downstream follows only the receiver account, preserves reciprocal evidence, and flags missing statements', () => {
  const sources = ['A', 'B', 'C'].map(id => ({ id, ownerAccount: id + '0001', fileName: id + '.csv' }));
  const row = (source, account, dir, time, fileLine, fields = {}) =>
    ({ source, account, dir, date: '2026-12-01', time, amount: 100, fileLine, ...fields });
  const start = row('A', 'B0001', 'out', '10:00:00', 2, { reference: 'ORDER-1111' });
  const mirror = row('B', 'A0001', 'in', '10:00:06', 3, { reference: 'ORDER-1111' });
  const middle = row('B', 'C0001', 'out', '10:20:00', 10, { sheet: '交易' });
  const end = row('C', 'D0001', 'out', '10:40:00', 4);
  const noise = row('A', 'E0001', 'out', '10:01:00', 5);
  const rec = { sources, txns: [start, mirror, middle, end, noise] };
  const result = zj.traceTransfer(rec, start, { direction: 'downstream' });
  assert.equal(result.steps.map(step => step.receiver).join(','), 'B0001,C0001,D0001');
  assert.equal(result.stop, 'missing-statement');
  assert.equal(result.windowStart, Date.UTC(2026, 11, 1, 10, 40));
  assert.equal(result.steps[1].evidence.sheet, '交易');
  assert.equal(result.steps[0].pair.status, 'reference');
  assert.equal(zj.traceAmounts(result).rootCents, 10000);
  assert.equal(zj.traceAmounts(result).pathCents, 30000);
  const snapshot = zj.snapshotUpstream(rec, { startKey: 'root', options: { selections: new Map() } }, result, '缺账单');
  assert.equal(snapshot.direction, 'downstream');
  assert.equal(snapshot.rows[1][8], 'B.csv · 交易 第 10 行');
});

test('downstream treats same-amount, split, fee, refund and unknown-time results as review candidates', () => {
  const sources = ['A', 'B'].map(id => ({ id, ownerAccount: id + '0001' }));
  const row = (source, account, time, amount, fileLine, note = '') =>
    ({ source, account, dir: 'out', date: '2026-12-01', time, amount, fileLine, note });
  const start = row('A', 'B0001', '10:00:00', 100, 2);
  const unrelated = row('A', 'K0001', '10:05:00', 100, 3);
  const refund = row('B', 'A0001', '10:05:00', 100, 4, '退款');
  const sixty = row('B', 'D0001', '10:10:00', 60, 5);
  const forty = row('B', 'E0001', '10:15:00', 40, 6);
  const payout = row('B', 'F0001', '10:16:00', 98, 7);
  const fee = row('B', 'G0001', '10:16:00', 2, 8, '交易手续费');
  const unknown = row('B', 'H0001', '', 100, 9);
  const result = zj.traceTransfer({ sources, txns: [start, unrelated, refund, sixty, forty, payout, fee, unknown] },
    start, { direction: 'downstream' });
  assert.equal(result.stop, 'ambiguous');
  assert.equal(result.steps.length, 1);
  assert.equal(result.candidateCount, 1);
  assert.equal(result.undatedCount, 1);
  assert.equal(result.combinations.map(group => group.type).sort().join(','), '手续费差额,拆分转账,退款候选');
});

test('CSV provenance counts blank and embedded lines and keeps source values as strings', () => {
  const parsed = zj.parseBillText([
    '交易时间,对方账号,金额,备注',
    '',
    '2026-12-01 10:30:00,00000000000000001234,-100,"首行',
    '续行"',
    '2026-12-01 11:30:00,00000000000000001111,-50,核对',
  ].join(String.fromCharCode(13, 10)), 'bank', '银行.csv');
  assert.equal(parsed.txns.map(txn => txn.fileLine).join(','), '3,5');
  assert.equal(parsed.txns[0].account, '00000000000000001234');
  assert.equal(parsed.txns[0].originalFields[1][1], '00000000000000001234');
  assert.equal(parsed.txns[0].originalFields[3][1].split(String.fromCharCode(10))[1], '续行');
});

test('Excel imports named sheets and preserves offset rows and original text from each sheet', async () => {
  const xlsx = require('../vendor/xlsx.full.min.js');
  const wb = xlsx.utils.book_new();
  const header = ['交易时间', '对方账号', '金额', '备注'];
  const first = {};
  xlsx.utils.sheet_add_aoa(first, [header], { origin: 'B4' });
  xlsx.utils.sheet_add_aoa(first, [['2026-12-01 10:30:01', '00000000000000001234', -100, '第一条']], { origin: 'B7' });
  xlsx.utils.book_append_sheet(wb, first, '第一张');
  xlsx.utils.book_append_sheet(wb, xlsx.utils.aoa_to_sheet([['只是说明']]), '说明');
  xlsx.utils.book_append_sheet(wb, xlsx.utils.aoa_to_sheet([
    header, ['2026-12-01 11:30:01', '00000000000000004567', -200, '第二条']
  ]), '第二张');
  const buffer = xlsx.write(wb, { bookType: 'xlsx', type: 'array' });
  const record = { id: 'sheet-provenance', sources: [], txns: [] };
  const report = await zj.importFiles(record, [{ name: '合成.xlsx', arrayBuffer: async () => buffer }], 'bank', { ownerAccount: 'A0001' });
  assert.equal(report.totals.added, 2);
  assert.equal(report.files[0].amounts.parsedOut, 30000);
  assert.match(report.files[0].errors[0], /说明/);
  assert.equal(record.txns.map(txn => txn.sheet + ':' + txn.fileLine).join(','), '第一张:7,第二张:2');
  assert.equal(record.txns[0].account, '00000000000000001234');
  assert.equal(record.txns[0].originalFields[3][1], '第一条');
});

test('victim ledger excludes conflicting registrations and counts paired statement copies once', () => {
  const sources = ['A', 'B'].map(id => ({ id, ownerAccount: id + '0001' }));
  const sent = { source: 'A', account: 'B0001', dir: 'out', date: '2026-12-01', time: '10:00:00',
    amount: 100, fileLine: 2, reference: 'ORDER-0001' };
  const received = { ...sent, source: 'B', account: 'A0001', dir: 'in', fileLine: 3 };
  const rec = { sources, txns: [sent, received] };
  const snapshot = (txn, attrs) => {
    const options = { direction: 'downstream', selections: new Map() };
    return zj.snapshotUpstream(rec, { startKey: txn.source, options, ...attrs }, zj.traceTransfer(rec, txn, options), '');
  };
  const attrs = { actualPayer: '材料登记甲', victim: 'V-001', attributedAmount: '75.50', refundAmount: '20', reviewNote: '退款凭证第 1 行' };
  const first = snapshot(sent, attrs);
  const same = snapshot(received, attrs);
  assert.equal(first.allocation.unallocatedCents, 2450);
  assert.equal(first.allocation.key, same.allocation.key);
  assert.equal(zj.victimLedger([first, same]).victims[0].roots.length, 1);
  assert.equal(zj.victimLedger([first, same]).victims[0].refunded, 2000);
  const conflict = zj.victimLedger([first, snapshot(received, { ...attrs, refundAmount: '25' })]);
  assert.equal(conflict.victims.length, 0);
  assert.equal(conflict.conflicts.length, 1);
  assert.throws(() => snapshot(sent, { ...attrs, refundAmount: '101' }), /不能超过/);
  assert.throws(() => snapshot(sent, { ...attrs, reviewNote: '' }), /材料依据/);
});

test('local cross-case hits only include exact normalized complete accounts and source evidence', () => {
  const row = { account: 'A 0001', source: 'statement', fileLine: 7, amount: 12 };
  const records = [
    { caseId: 'current', txns: [row] },
    { caseId: '', txns: [row] },
    { caseId: 'other', caseName: '合成二号', txns: [row, { account: 'XXXX0001' }, { account: 'A00010' }],
      sources: [{ id: 'statement', fileName: '归属.csv', ownerAccount: 'B0001' }] },
  ];
  const found = zj.findAccountAcrossCases(records, 'current', 'A-0001');
  assert.equal(found.length, 1);
  assert.equal(found[0].caseName, '合成二号');
  assert.equal(found[0].evidence.fileLine, 7);
});

test('cancelling an import before commit preserves both previously saved data and selected files for retry', async () => {
  const rec = await zj.create({ name: '可重试' });
  const contents = new TextEncoder().encode('交易时间,对方账号,金额\n2026-12-01 10:30:00,B0001,-50\n');
  const file = { name: '重试.csv', arrayBuffer: async () => contents.buffer };
  const controller = new AbortController();
  await assert.rejects(zj.importFiles(rec, [file], 'bank', {
    signal: controller.signal, onProgress: () => controller.abort()
  }), { name: 'AbortError' });
  assert.equal((await zj.get(rec.id)).txns.length, 0);
  assert.equal((await zj.importFiles(rec, [file], 'bank')).totals.added, 1);
});

test('refund scenario distributes integral cents once and caps allocation at recorded outstanding amounts', () => {
  const victims = [{ name:'V-1', total: 150, refunded: 50 }, { name:'V-2', total: 100, refunded: 0 },
    { name:'V-3', total: 100, refunded: 0 }];
  assert.equal(zj.calculateRefundScenario(victims, 100).map(x => x.allocation).join(','), '34,33,33');
  assert.equal(zj.calculateRefundScenario(victims, 999).map(x => x.allocation).join(','), '100,100,100');
  assert.equal(zj.calculateRefundScenario([{ name:'V-1', total: 100, refunded:100 }], 200)[0].allocation, 0);
});

test('mixed flow calculates a possible interval for each outgoing payment without assigning commingled principal twice', () => {
  const event = (dir, amount) => ({ txn: { dir, amount } });
  const result = zj.calculateMixedFlow(5000, 10000, [event('out', 80), event('in', 10), event('out', 20), event('out', 60)]);
  assert.equal(result.payouts.map(row => row.minCents + ':' + row.maxCents).join(','), '3000:8000,0:2000,0:6000');
  assert.equal(result.remainingMin, 0);
  assert.equal(result.remainingMax, 0);
  assert.throws(() => zj.calculateMixedFlow(0, 10000, [event('out', 101)]), /超过可用余额/);
});

test('bzl-zijin: optimized O(N log N) anomaly rules R5/R8/R9 and ZIP bomb guard', async () => {
  const zj = loadZijinSandbox();
  const txns = [];
  // R5 (small normal txns then sudden big) + R8 (small probe <=100 then big >=10000 within 10min)
  for (let i = 1; i <= 12; i++) {
    const day = String(i).padStart(2, '0');
    txns.push({ id: 'p' + i, dir: 'out', amount: 1, date: `2026-11-${day}`, time: '10:00:00', cp: '卡甲', acct: 'A1' });
    txns.push({ id: 'b' + i, dir: 'out', amount: 50000, date: `2026-11-${day}`, time: '10:03:00', cp: '卡甲', acct: 'A1' });
  }
  // R9 (fixed commission ~1% after big in)
  for (let i = 1; i <= 12; i++) {
    const day = String(i).padStart(2, '0');
    txns.push({ id: 'ci' + i, dir: 'in', amount: 20000, date: `2026-10-${day}`, time: '14:00:00', cp: '卡乙', acct: 'B1' });
    txns.push({ id: 'co' + i, dir: 'out', amount: 200, date: `2026-10-${day}`, time: '14:02:00', cp: '卡乙', acct: 'B1' });
  }
  const bundle = zj.analyzeAnomalies({
    id: 'test-rec',
    txns,
    settings: { rule5SmallAmt: 500, rule5BigAmt: 20000, rule8MonthCount: 3, rule9MonthCount: 3, rule9MonthAmt: 1000 }
  });
  assert.ok(bundle && Array.isArray(bundle.rules));
  const byId = new Map(bundle.rules.map(r => [r.id, r]));
  assert.ok(byId.get('R5').hits.length > 0, 'R5 should hit');
  assert.ok(byId.get('R8').hits.length > 0, 'R8 should hit');
  assert.ok(byId.get('R9').hits.length > 0, 'R9 should hit');

  // Crafted ZIP with fraudulent uncompressed size > 100MB must be rejected
  const nameBuf = Buffer.from('bomb.csv', 'utf8');
  const lh = Buffer.alloc(30 + nameBuf.length);
  lh.writeUInt32LE(0x04034b50, 0);
  lh.writeUInt16LE(8, 8); // deflate
  lh.writeUInt32LE(10, 18); // compSize = 10
  lh.writeUInt32LE(200 * 1024 * 1024, 22); // uncompSize = 200MB
  lh.writeUInt16LE(nameBuf.length, 26);
  nameBuf.copy(lh, 30);
  const cd = Buffer.alloc(46 + nameBuf.length);
  cd.writeUInt32LE(0x02014b50, 0);
  cd.writeUInt16LE(8, 10);
  cd.writeUInt32LE(10, 20);
  cd.writeUInt32LE(200 * 1024 * 1024, 24);
  cd.writeUInt16LE(nameBuf.length, 28);
  cd.writeUInt32LE(0, 42);
  nameBuf.copy(cd, 46);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(1, 8);
  eocd.writeUInt16LE(1, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(lh.length + 10, 16);
  const fakeZip = Buffer.concat([lh, Buffer.alloc(10), cd, eocd]);
  const ab = fakeZip.buffer.slice(fakeZip.byteOffset, fakeZip.byteOffset + fakeZip.byteLength);
  await assert.rejects(() => zj.readZipEntries(ab), /上限|过大|压缩比|异常|超限|限制/);
});

