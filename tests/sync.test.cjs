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
      let capacity = 20;
      const sheet = {
        getMaxRows: () => capacity,
        insertRowsAfter(row, count) { check(locked && row === capacity && count > 0, 'invalid row expansion'); capacity += count; },
        setFrozenRows() {},
        getLastRow: () => cells.reduce((last, row, i) => row && row.some(v => v !== '') ? i + 1 : last, 0),
        getRange(row, col, height = 1, width = 1) {
          check(row + height - 1 <= capacity, 'range exceeds row capacity');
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
    const fields = new Map();
    const document = { createElement() {
      return {textContent:'', get innerHTML() { return this.textContent.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;'); }};
    }, getElementById(id) {
      if (!fields.has(id)) fields.set(id, {innerHTML:'', textContent:'', hidden:false});
      return fields.get(id);
    }};
    const local = {
      getItem: key => stored.get(key) ?? null,
      setItem: (key, value) => { stored.set(key, String(value)); },
      removeItem: key => { stored.delete(key); }
    };
    local.setItem('lc_gas_url', 'https://example.invalid/gas');
    local.setItem('lc_gas_key', 'test-key');
    return new Function('localStorage', 'fetch', 'AbortController', 'setTimeout', 'clearTimeout', 'alert', 'document', script + `
      renderAll = renderSyncStatus = setSyncIndicator = function(){};
      return { commit, flush, pull, canEdit, budgetForMonth, eventCalc, fundBalance, commonBudgetInfo, scheduledExpenses, refundsForMonth, cardPerformanceExpenses, allowanceInfo, monthPlanDrafts, planGoal, recordedPlanAmount, balanceThrough, fundPlanNeed,
        availablePlanTransactions, readBulkText, bulkTransaction,
        showPlan: function(who,month){ tab = who; viewMonth = month; renderPlanPanel(); return document; },
        showPersonal: function(who,month){ tab = who; viewMonth = month; renderLedger(); return document; },
        showCommon: function(month){ viewMonth = month; renderCommonCard(); renderSharedPlan(); return document; },
        scheduledEntryId,
        state: function(){ return D; }, queued: function(){ return pending.length; }, settled: function(){ return flushP; } };
    `)(local, (url, opts) => {
      check(/^https:\/\/example\.invalid\/gas(?:\?|$)/.test(url), 'unexpected GAS host');
      return Promise.resolve(fetchFn(opts)).then(value => ({json: () => Promise.resolve(value)}));
    }, class { abort() {} }, () => 0, () => {}, () => {}, document);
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
  check(reopened.queued() === 1 && !stored.has('lc_pending') && stored.has('lc_pending_v2'), 'queued operation survives app reload in isolated V2 storage');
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

  const common = client(transport);
  await common.pull();
  const rule = {id: 'water', from: '2026-12', until: '', name: '합성 공과금', cat: '관리비', day: 31, amount: null};
  common.commit({t: 'recurring', rule});
  await common.settled();
  const schedule = month => common.scheduledExpenses(common.state(), month);
  const budget = month => common.commonBudgetInfo(common.state(), month);
  const refund = month => common.refundsForMonth(common.state(), month);
  const dashboard = common.showCommon('2026-12');
  check(dashboard.getElementById('ledgerCard').innerHTML.includes('금액 미정 1건') &&
    dashboard.getElementById('scheduledPending').innerHTML.includes('금액 미정'),
    'common budget and schedule display unknown amounts');
  common.commit({t:'ruleAmount',id:'water',month:'2026-12',amount:700});
  await common.settled();
  check(budget('2026-12').planned === 700 && budget('2027-01').unknown === 1, 'confirmed utility amount applies for one month only');
  common.commit({t:'ruleAmount',id:'water',month:'2026-12',amount:null});
  await common.settled();
  check(schedule('2026-11').length === 0 && schedule('2027-02')[0].due === '2027-02-28', 'recurring item starts on its month and uses the last day in short months');
  check(budget('2026-12').unknown === 1 && budget('2026-12').available === 4000, 'unknown amount is counted and does not reserve budget');

  common.commit({t: 'recurring', rule: {...rule, from: '2027-01', amount: 450}});
  await common.settled();
  check(budget('2026-12').unknown === 1 && budget('2027-01').planned === 450, 'future edit leaves historical recurring amount intact');
  const sharedItem = {...expense('shared'), date: '2027-01-31', amount: 550, pay: '신용카드'};
  const shared = {rule: 'water', month: '2027-01', payer: 'yj', card: 'card'};
  common.commit({t: 'ex', l: 'common', item: sharedItem, shared});
  await common.settled();
  check(schedule('2027-01')[0].paid.id === 'shared' && budget('2027-01').planned === 0 && budget('2027-01').spent === 550 && budget('2027-01').available === -550, 'a linked payment removes the reserve and is counted once');
  check(common.state().ledgers.yj.expenses.length === 1 && common.cardPerformanceExpenses(common.state(), 'yj','2027-01')[0].amount === 550 &&
    common.cardPerformanceExpenses(common.state(), 'jh','2027-01').length === 0, 'shared card transaction contributes only to the right card performance');
  check(refund('2027-02').some(r => r.expense.id === 'shared' && !r.paid), 'pending refund remains visible in the following month');
  common.showCommon('2027-01');
  check(dashboard.getElementById('ledgerCard').innerHTML.includes('550원 부족') &&
    !dashboard.getElementById('scheduledPaidGroup').hidden &&
    dashboard.getElementById('refundPending').innerHTML.includes('입금 확인'), 'dashboard shows overspend, completed payment and pending refund');
  common.commit({t: 'refund', id: 'shared', payer: 'yj', amount: 550, date: '2027-02-01'});
  await common.settled();
  check(refund('2027-02').some(r => r.expense.id === 'shared' && r.paid === '2027-02-01') &&
    read().income.length === 1 && budget('2027-01').spent === 550, 'refund confirmation adds no cash transaction and preserves spend');
  common.commit({t: 'refund', id: 'shared', payer: 'yj', amount: 550, date: ''});
  await common.settled();
  check(refund('2027-02').some(r => r.expense.id === 'shared' && !r.paid), 'refund confirmation can be reverted');

  const v6 = read();
  v6.v2 = {'expense:shared': {payer:'jh'}};
  check(write({...v6, _expectedRev: v6._rev}).ok && read().v2['expense:shared'].payer === 'yj', 'schema 6 writes cannot change schema 7 data');
  const revBeforeBadV2 = read()._rev;
  check(write({...read(), _expectedRev: revBeforeBadV2, _writeV2: true, v2: {'expense:shared': null}}).error === 'bad request' && read()._rev === revBeforeBadV2, 'bad V2 data is rejected before writes');

  common.commit({t: 'ex', l: 'common', item: {...sharedItem, date:'2027-02-01'}, shared});
  await common.settled();
  check(!schedule('2027-01')[0].paid && !schedule('2027-02')[0].paid, 'moving a payment reopens original month and does not automatically close destination month');

  common.commit({t: 'ex', l: 'common', item: {...sharedItem, date:'2027-02-01'}, shared:{...shared, month:'2027-02'}});
  await common.settled();
  check(schedule('2027-02')[0].paid.id === 'shared', 'an existing transaction can be relinked in its new month');
  common.commit({t: 'exDel', l: 'common', id:'shared'});
  await common.settled();
  check(!schedule('2027-02')[0].paid && !read().v2['expense:shared'] && !refund('2027-02').length, 'deleting the linked expense removes the refund and reopens the occurrence');
  common.commit({t: 'recurring', rule:{id:'water', from:'2027-03', disabled:true}});
  await common.settled();
  check(schedule('2027-03').length === 0 && schedule('2027-02').length === 1, 'ending a recurrence leaves past occurrence intact');
  common.commit({t:'recurring',rule:{...rule,id:'backup',from:'2027-01',amount:300}});
  common.commit({t:'recurring',rule:{...rule,id:'backup',from:'2027-06',amount:400}});
  await common.settled();
  const generated = common.scheduledEntryId(common.state(),'backup','2027-01');
  common.commit({t:'ex',l:'common',item:{...sharedItem,id:generated,date:'2027-02-01'}});
  await common.settled();
  check(common.scheduledEntryId(common.state(),'backup','2027-01') !== generated, 'reopening a scheduled payment cannot overwrite a moved transaction');
  common.commit({t:'recurring',rule:{id:'backup',from:'2027-03',disabled:true}});
  await common.settled();
  check(schedule('2027-06').length === 0 && schedule('2027-02').some(x=>x.rule.id==='backup'), 'stopping a rule removes pre-scheduled future changes but keeps earlier occurrences');

  const allowance = client(transport);
  await allowance.pull();
  const info = (who, month) => allowance.allowanceInfo(allowance.state(), who, month);
  const entry = (l,id,date,cat,amount,allowanceExclude=false) =>
    allowance.commit({t:'ex', l, item:{...expense(id),date,cat,amount}, allowanceExclude});
  check(info('yj','2027-01') === null, 'personal allowance is inactive before configuration');
  allowance.commit({t:'allowance', l:'yj', setting:{start:'2027-01', balance:20000}});
  allowance.commit({t:'allowance', l:'jh', setting:{start:'2026-12', balance:0}});
  entry('yj','a-before','2026-12-31','커피',10000);
  entry('yj','a-cafe','2027-01-02','커피',100000);
  entry('yj','a-invest','2027-01-03','투자',200000);
  entry('yj','a-fixed','2027-01-04','보험',100000);
  entry('yj','a-excluded','2027-01-05','커피',40000,true);
  entry('jh','a-other','2026-12-31','식비',10000);
  allowance.commit({t:'allowanceCats', l:'yj', month:'2027-02', cats:['식비','투자']});
  entry('yj','a-feb-food','2027-02-01','식비',540000);
  entry('yj','a-feb-coffee','2027-02-01','커피',39000);
  entry('yj','a-feb-invest','2027-02-01','투자',200000);
  entry('yj','a-march','2027-03-01','식비',50000);
  await allowance.settled();
  const jan = info('yj','2027-01');
  const feb = info('yj','2027-02');
  check(info('yj','2026-12') === null && jan.base === 300000 && jan.carry === 20000 && jan.spent === 100000 && jan.remaining === 220000, 'first month uses opening balance and excludes older, fixed, investment and flagged transactions');
  check(feb.carry === 220000 && feb.spent === 540000 && feb.remaining === -20000 && feb.usage > 100, 'future selection affects only its effective month, including an explicit overspend');
  check(info('yj','2027-03').carry === 0 && info('yj','2027-03').remaining === 250000 && info('yj','2027-05').carry === 550000, 'no negative carry and positive balances accumulate through an empty month');
  check(info('jh','2027-01').carry === 290000 && info('jh','2027-01').spent === 0, 'separate ledger carries across December and January');
  check(!allowance.showPersonal('yj','2027-02').getElementById('personalFinance').hidden &&
    allowance.showPersonal('yj','2027-02').getElementById('ledgerCard').innerHTML.includes('20,000원 초과'), 'personal dashboard shows overspend and retains existing finance details');
  check(read().v2['allowanceexpense:yj:a-excluded'].excluded && read().v2['allowancecats:yj:2027-02'].cats.includes('식비'), 'allowance metadata persists to Sheets model');
  entry('yj','a-cafe','2027-01-02','커피',110000);
  await allowance.settled();
  check(info('yj','2027-02').carry === 210000 && info('yj','2027-02').remaining === -30000, 'backdated update recomputes carry');
  allowance.commit({t:'allowanceCats', l:'yj', month:'2027-04', cats:[]});
  entry('yj','a-april','2027-04-01','식비',50000);
  allowance.commit({t:'exDel', l:'yj', id:'a-excluded'});
  await allowance.settled();
  check(info('yj','2027-04').spent === 0 && !read().v2['allowanceexpense:yj:a-excluded'], 'empty category selection is preserved and deleting a transaction removes the exclusion');
  const secondDevice = client(transport);
  await secondDevice.pull();
  check(secondDevice.allowanceInfo(secondDevice.state(),'yj','2027-02').remaining === -30000, 'allowance state and derived carry load on another device');

  const planner = client(transport);
  await planner.pull();
  const plan = (who,month) => planner.monthPlanDrafts(planner.state(),month)[who];
  const goal = (who,month,item) => planner.planGoal(planner.state(),who,month,item,plan(who,month));
  const actual = (who,month,item) => planner.recordedPlanAmount(planner.state(),who,month,item);
  planner.commit({t:'eventCutover',anchor:{date:'2026-12-20',balance:1000}});
  planner.commit({t:'goal',l:'emergency',v:1600});
  planner.commit({t:'planBase',l:'yj',month:'2026-12',amounts:{salary:3000,saving:300,housing:100,event:700,emergency:300,travel:100,isa:2000}});
  planner.commit({t:'planBase',l:'jh',month:'2026-12',amounts:{salary:2800,saving:200,housing:100,event:500,emergency:300,travel:100,isa:1600}});
  await planner.settled();
  planner.commit({t:'planMonth',month:'2026-12'});
  await planner.settled();
  check(goal('yj','2026-12','event') === 500 && goal('jh','2026-12','event') === 500 && goal('yj','2026-12','emergency') === 0, 'fund targets split the shortage and emergency is paused by default');
  check(goal('yj','2026-12','isa') === 1500 && goal('jh','2026-12','isa') === 1100 && goal('yj','2026-12','shared') === 3000, 'ISA allocation and common contribution are per person');
  const decemberPanel = planner.showPlan('yj','2026-12');
  check(decemberPanel.getElementById('planReminders').innerHTML.includes('아직 이번 달 ISA에 투자하지 않았어요.'), 'unfulfilled ISA goal has the requested message');

  planner.commit({t:'planActual',l:'yj',month:'2026-12',item:'event',actual:{mode:'manual',date:'2026-12-24',amount:200}});
  planner.commit({t:'planActual',l:'yj',month:'2026-12',item:'isa',actual:{mode:'manual',date:'2026-12-24',amount:300}});
  await planner.settled();
  check(planner.balanceThrough(planner.state(),'event','2026-12-20') === 1000 &&
    planner.balanceThrough(planner.state(),'event','2026-12-31') === 1200, 'actual event deposit increases balance only after cutover; old assumptions do not add money');
  planner.showPlan('yj','2026-12');
  check(actual('yj','2026-12','isa') === 300 &&
    decemberPanel.getElementById('planReminders').innerHTML.includes('1,200원 남았어요'), 'partial ISA fulfilment displays the remaining target');
  check(goal('yj','2026-12','isa') === 1500, 'actual fund deposit does not change the frozen ISA target');

  planner.commit({t:'planBase',l:'yj',month:'2026-12',amounts:{salary:3000,saving:300,housing:100,event:700,emergency:300,travel:100,isa:2200}});
  planner.commit({t:'fundPause',month:'2027-01',paused:false});
  await planner.settled();
  check(goal('yj','2026-12','isa') === 1500 && goal('yj','2027-01','event') === 400 &&
    goal('yj','2027-01','emergency') === 200 && goal('yj','2027-01','isa') === 1600, 'future plan uses confirmed balance and resumes emergency deposits, while frozen plan stays fixed');
  planner.commit({t:'planMonth',month:'2027-01'});
  await planner.settled();
  planner.commit({t:'planEdit',l:'yj',month:'2027-01',amounts:{...plan('yj','2027-01').amounts,travel:700}});
  await planner.settled();
  check(goal('yj','2027-01','travel') === 700 && goal('yj','2027-02','travel') === 100, 'single month override does not change the default');
  planner.commit({t:'in',l:'emergency',item:{id:'target-reached',date:'2027-01-01',name:'합성 입금',amount:400}});
  await planner.settled();
  check(goal('yj','2027-01','emergency') === 200 && goal('yj','2027-02','emergency') === 0, 'reaching target stops future allocations without changing a frozen month');
  planner.commit({t:'ex',l:'emergency',item:{...expense('emergency-out'),date:'2027-02-01',amount:200}});
  await planner.settled();
  check(goal('yj','2027-03','emergency') === 100, 'falling below target resumes an enabled replenishment plan');

  planner.commit({t:'in',l:'yj',item:{id:'salary-confirmed',date:'2026-12-25',name:'합성 급여',amount:3000}});
  planner.commit({t:'planActual',l:'yj',month:'2026-12',item:'salary',actual:{mode:'linked',ids:['salary-confirmed']}});
  planner.commit({t:'planActual',l:'yj',month:'2027-01',item:'travel',actual:{mode:'linked',ids:['travel']}});
  planner.commit({t:'planActual',l:'jh',month:'2027-01',item:'travel',actual:{mode:'linked',ids:['travel']}});
  await planner.settled();
  check(actual('yj','2026-12','salary') === 3000 && actual('yj','2027-01','travel') === 3000 &&
    actual('jh','2027-01','travel') === 0 && read().ledgers.travel.income.length === 1, 'linked actuals use existing transactions and one fund deposit is not claimed twice');
  planner.commit({t:'planActual',l:'yj',month:'2026-12',item:'event',actual:{mode:'manual',date:'2026-12-24',amount:0}});
  await planner.settled();
  check(actual('yj','2026-12','event') === 0 && planner.balanceThrough(planner.state(),'event','2026-12-31') === 1000,
    'cancelling direct fund confirmation also reverses its generated deposit');

  const pasted = planner.readBulkText('2027-01-15 | 합성 커피 | 5,500 | 커피 | 신용카드 | 합성 카드\n\n2027-02-29 | 합성 오류 | 1 | 커피 | 현금');
  check(pasted.length === 2 && pasted[0].cells[5] === '합성 카드', 'bulk parsing trims cells, ignores blank lines and keeps card name');
  const raw = {date:pasted[0].cells[0],name:pasted[0].cells[1],amount:pasted[0].cells[2],cat:pasted[0].cells[3],pay:pasted[0].cells[4],card:'card'};
  const validBulk = planner.bulkTransaction(raw,'yj',planner.state());
  check(!validBulk.errors.length && validBulk.item.amount === 5500 && validBulk.item.card === 'card', 'bulk accepts a valid amount and card');
  check(planner.bulkTransaction({...raw,date:'2027-02-29',name:'=SUM(1,2)',amount:'1,23'},'yj',planner.state()).errors.length === 3, 'bulk catches invalid local date, formula and malformed amount');
  check(planner.bulkTransaction({...raw,card:'unknown'},'yj',planner.state()).errors.includes('카드'), 'bulk rejects a missing card ID');
  const secondImporter = client(transport);
  await secondImporter.pull();
  planner.commit({t:'expenseBatch',l:'yj',entries:[{item:{...validBulk.item,id:'bulk-first'},allowDuplicate:false}]});
  secondImporter.commit({t:'expenseBatch',l:'yj',entries:[{item:{...validBulk.item,id:'bulk-second'},allowDuplicate:false}]});
  await Promise.all([planner.settled(),secondImporter.settled()]);
  check(read().ledgers.yj.expenses.filter(e=>e.name==='합성 커피').length === 1, 'concurrent bulk imports retain one copy of the same transaction');
  planner.commit({t:'expenseBatch',l:'yj',entries:[{item:{...validBulk.item,id:'bulk-approved'},allowDuplicate:true}]});
  await planner.settled();
  planner.commit({t:'expenseBatch',l:'yj',entries:[{item:{...validBulk.item,id:'bulk-approved'},allowDuplicate:true}]});
  await planner.settled();
  check(read().ledgers.yj.expenses.filter(e=>e.name==='합성 커피').length === 2, 'explicit separate transaction is saved and replay keeps the same ID');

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
    check(opts.method !== 'POST', 'schema 7 app must not write to schema 6 server');
    return {...read(), _schema: 6};
  }, new Map([['lc_pending', JSON.stringify([{t: 'ex', item: expense('later')}])]]));
  await oldServer.flush();
  check(oldServer.queued() === 1, 'pending record survives schema mismatch');
  const legacyOp = {t:'ex', item:expense('from-v5')};
  const oldQueue = new Map([['lc_pending',JSON.stringify([legacyOp])]]);
  const upgraded = client(transport,oldQueue);
  check(upgraded.queued() === 1 && !oldQueue.has('lc_pending'), 'old op migrates into V2 queue');
  await upgraded.flush();
  check(upgraded.queued() === 0 && hasExpenses('a','b','from-v5', 'scheduled-backup-2027-01'), 'migrated old op still uploads with V2');
  const restarted = client(transport,oldQueue);
  check(restarted.queued() === 0, 'migration is not replayed after successful upload');
  const batchSize = 50;
  restarted.commit({t:'expenseBatch',l:'common',entries:Array.from({length:batchSize},(_,i)=>({
    item:{...expense('growth-'+i),name:'합성 일괄 등록 '+i},allowDuplicate:false
  }))});
  await restarted.settled();
  check(read().expenses.filter(e=>e.id.startsWith('growth-')).length === batchSize &&
    sheets.get('Expenses').getMaxRows() >= batchSize + 1, 'large batch expands the sheet before writing');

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
