'use strict';

async function verifySync(gasSource, htmlSource) {
  const check = (condition, description) => {
    if (!condition) throw new Error(description);
  };

  // GAS 없이 합성 데이터로 서버의 잠금과 시트 쓰기를 실행한다.
  const sheets = new Map();
  const properties = new Map([['LC_KEY', 'test-key']]);
  let locked = false;
  let failSheet = '';
  const spreadsheet = {
    getSheetByName: name => sheets.get(name) || null,
    insertSheet(name) {
      const cells = [];
      const sheet = {
        setFrozenRows() {},
        getLastRow: () => cells.reduce((last, row, i) => row && row.some(v => v !== '') ? i + 1 : last, 0),
        getRange(row, col, height = 1, width = 1) {
          const get = (i, j) => cells[row + i - 1]?.[col + j - 1] ?? '';
          return {
            getValues: () => Array.from({length: height}, (_, i) => Array.from({length: width}, (_, j) => get(i, j))),
            getValue: () => get(0, 0),
            setValues(values) {
              check(locked, 'sheet write outside server lock');
              if (failSheet === name && row === 2) {
                failSheet = '';
                throw new Error('injected sheet write failure');
              }
              check(values.length === height && values.every(line => line.length === width), 'range dimensions');
              values.forEach((line, i) => {
                const target = cells[row + i - 1] ||= [];
                line.forEach((v, j) => { target[col + j - 1] = v; });
              });
              return this;
            },
            setFontWeight() { return this; },
            setBackground() { return this; },
            setNumberFormat() { return this; }
          };
        }
      };
      sheets.set(name, sheet);
      return sheet;
    }
  };
  const server = new Function('SpreadsheetApp', 'PropertiesService', 'ContentService', 'LockService',
    gasSource + '\nreturn {doGet, doPost};')(
    {getActiveSpreadsheet: () => spreadsheet, flush: () => check(locked, 'spreadsheet flushed outside lock')},
    {getScriptProperties: () => ({getProperty: key => properties.get(key)})},
    {MimeType: {JSON: 'JSON'}, createTextOutput: value => ({setMimeType: () => JSON.parse(value)})},
    {getScriptLock: () => ({
      waitLock() { check(!locked, 'nested server lock'); locked = true; },
      releaseLock() { check(locked, 'unlock without lock'); locked = false; }
    })}
  );
  const read = () => server.doGet({parameter: {key: 'test-key'}});
  const write = (data, key = 'test-key') => server.doPost({postData: {contents: JSON.stringify({...data, _key: key})}});
  const expense = id => ({id, date: '2026-12-15', name: '합성 ' + id, cat: '식비', amount: 1000, pay: '현금'});
  const hasExpenses = (...ids) => read().expenses.map(x => x.id).sort().join(',') === ids.sort().join(',');

  const script = htmlSource.split('<script>')[1].split('// ── 초기화')[0];
  function client(fetchFn, stored = new Map()) {
    const local = {
      getItem: key => stored.get(key) ?? null,
      setItem: (key, value) => { stored.set(key, String(value)); },
      removeItem: key => { stored.delete(key); }
    };
    local.setItem('lc_gas_url', 'https://example.invalid/gas');
    local.setItem('lc_gas_key', 'test-key');
    return new Function('localStorage', 'fetch', 'AbortController', 'setTimeout', 'clearTimeout', 'alert', script + `
      renderAll = renderSyncStatus = setSyncIndicator = function(){};
      return { commit, flush, pull, canEdit, budgetForMonth, eventCalc, fundBalance,
        state: function(){ return D; }, queued: function(){ return pending.length; }, settled: function(){ return flushP; } };
    `)(local, (url, opts) => {
      check(/^https:\/\/example\.invalid\/gas(?:\?|$)/.test(url), 'unexpected GAS host');
      return Promise.resolve(fetchFn(opts)).then(value => ({json: () => Promise.resolve(value)}));
    }, class { abort() {} }, () => 0, () => {}, () => {});
  }

  const v5 = read();
  delete v5._rev;
  delete v5._schema;
  v5.ledgers.yj.cards = [{id: 'card', name: '합성 카드', target: 10000}];
  v5.ledgers.yj.expenses = [{...expense('card-exp'), pay: '신용카드', card: 'card'}];
  v5.ledgers.emergency.income = [{id: 'deposit', date: '2026-12-01', name: '합성 입금', amount: 1200}];
  v5.ledgers.travel.income = [{id: 'travel', date: '2027-01-01', name: '합성 여행 입금', amount: 3000}];
  v5.eventCfg = {target: 2000, each: 100, anchor: {date: '2026-12-10', balance: 2000}};
  v5.ledgers.event.expenses = [
    {...expense('anchor'), date: '2026-12-10', amount: 900},
    {...expense('after'), amount: 500}
  ];
  v5.goals = {emergency: 0};
  v5.deposits = {'2026-11': {yj: 3000, jh: 3000}, '2027-01': {yj: 0, jh: 0}};
  v5.budgets = {'2026-11': 6000, '2027-01': 0};
  check(write(v5).ok && read()._rev === 1, 'accept legacy write in compatibility mode');
  const legacy = read(); // 구버전도 GET 응답의 _rev를 그대로 보낼 수 있다.
  delete legacy.ledgers.emergency;
  delete legacy.ledgers.travel;
  delete legacy.goals;
  delete legacy.ledgers.yj.expenses[0].pay;
  delete legacy.ledgers.yj.expenses[0].card;
  check(write(legacy).ok, 'legacy write with read-only revision');
  const preserved = read();
  check(preserved.ledgers.yj.expenses[0].card === 'card' && preserved.ledgers.yj.cards.length === 1, 'old client keeps the card and its transaction');
  check(preserved.ledgers.emergency.income.length === 1 && preserved.ledgers.travel.income.length === 1 && preserved.goals.emergency === 0, 'old client keeps absent ledgers and zero goal');
  check(write({...preserved, _expectedRev: String(preserved._rev)}).error === 'bad request', 'malformed revision');
  check(write(preserved, 'wrong').error === 'unauthorized', 'incorrect write key');
  check(server.doGet({parameter: {key: 'wrong'}}).error === 'unauthorized', 'incorrect read key');

  properties.set('LC_REQUIRE_REVISION', '1');
  check(write(preserved).error === 'upgrade' && read()._rev === preserved._rev, 'block old writes after cutover, keep reading');
  const transport = opts => opts.method === 'POST'
    ? server.doPost({postData: {contents: opts.body}})
    : read();
  const a = client(transport);
  const b = client(transport);
  check(!a.canEdit(), 'first fetch must succeed before editing');
  await Promise.all([a.pull(), b.pull()]);
  check(a.budgetForMonth('2026-12') === 6000 && a.budgetForMonth('2027-02') === 0, 'monthly budget carry and explicit zero');
  check(a.eventCalc('2026-12').last.balance === 1500, 'anchor day expense counted only in anchor balance');
  check(a.fundBalance('emergency', '2026-12') === 1200 && a.fundBalance('travel', '2026-12') === 0, 'fund opening month totals');

  a.commit({t: 'ex', item: expense('a')});
  b.commit({t: 'ex', l: 'common', item: expense('b')});
  await Promise.all([a.settled(), b.settled()]);
  check(hasExpenses('a', 'b') && a.queued() === 0 && b.queued() === 0, 'concurrent writes both survive; offline op without ledger defaults to common');

  let interruption = 'before';
  const stored = new Map();
  const unreliable = opts => {
    if (opts.method === 'POST' && interruption) {
      if (interruption === 'after') transport(opts);
      return Promise.reject(new Error('connection lost'));
    }
    return transport(opts);
  };
  const c = client(unreliable, stored);
  await c.pull();
  c.commit({t: 'ex', item: expense('c')});
  await c.settled();
  check(c.queued() === 1 && hasExpenses('a', 'b'), 'offline save stays in pending');
  interruption = 'after';
  const reopened = client(unreliable, stored);
  check(reopened.queued() === 1, 'queued operation survives app reload');
  await reopened.flush();
  check(reopened.queued() === 1 && hasExpenses('a', 'b', 'c'), 'lost confirmation keeps pending while server has the record');
  interruption = '';
  await reopened.flush();
  check(reopened.queued() === 0 && hasExpenses('a', 'b', 'c'), 'retry after lost confirmation does not duplicate a transaction');

  const versionBeforeFailure = read()._rev;
  failSheet = 'Income';
  reopened.commit({t: 'in', item: {id: 'income', date: '2026-12-15', amount: 100, name: '합성 수입'}});
  await reopened.settled();
  check(read()._rev === versionBeforeFailure + 1 && reopened.queued() === 1, 'sheet failure invalidates older reads and keeps operation pending');
  check(write({...read(), _expectedRev: versionBeforeFailure}).error === 'conflict', 'stale snapshot rejected before writes');
  await reopened.flush();
  check(reopened.queued() === 0 && read().income[0].id === 'income' && hasExpenses('a', 'b', 'c'), 'retry after sheet write failure preserves records');

  let staleRead;
  let deferRead = false;
  const d = client(opts => {
    if (opts.method !== 'POST' && deferRead) {
      deferRead = false;
      const old = read();
      return new Promise(resolve => { staleRead = () => resolve(old); });
    }
    return transport(opts);
  });
  await d.pull();
  deferRead = true;
  const delayedPull = d.pull();
  d.commit({t: 'exDel', id: 'c'});
  await d.settled();
  staleRead();
  await delayedPull;
  check(hasExpenses('a', 'b') && d.state().expenses.length === 2, 'delayed pull cannot restore locally deleted row');

  let writes = 0;
  const busy = client(opts => {
    if (opts.method === 'POST') { writes++; return {ok: false, error: 'conflict'}; }
    return read();
  });
  await busy.pull();
  busy.commit({t: 'ex', item: expense('later')});
  await busy.settled();
  check(writes === 3 && busy.queued() === 1, 'conflict retry is bounded and pending is retained');

  const oldServer = client(opts => {
    check(opts.method !== 'POST', 'schema 6 app must not write to schema 5 server');
    return {...read(), _schema: 5};
  }, new Map([['lc_pending', JSON.stringify([{t: 'ex', item: expense('later')}])]]));
  await oldServer.flush();
  check(oldServer.queued() === 1, 'pending record survives schema mismatch');
}

if (typeof module !== 'undefined') module.exports = verifySync;

if (typeof require !== 'undefined' && require.main === module) {
  const fs = require('node:fs');
  const path = require('node:path');
  const root = path.resolve(__dirname, '..');
  verifySync(fs.readFileSync(path.join(root, 'Code.gs'), 'utf8'), fs.readFileSync(path.join(root, 'index.html'), 'utf8'))
    .then(() => console.log('Sync regression checks passed'))
    .catch(error => { console.error(error); process.exitCode = 1; });
}
