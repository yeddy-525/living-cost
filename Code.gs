// ─────────────────────────────────────────────────────────────────────────
// 생활비 가계부 GAS 백엔드
// 배포: 웹 앱 / 다음 사용자로 실행: 나 / 액세스: 모든 사람 (익명 포함)
// 배포 후 index.html의 DEFAULT_GAS_URL에 배포 URL을 붙여넣을 것
//
// 공유 키: 프로젝트 설정 > 스크립트 속성에 LC_KEY를 추가하면, 그 값이 맞는 요청만 처리함
// (이 파일은 공개 저장소에 올라가므로 키를 코드에 직접 적지 말 것)
// ─────────────────────────────────────────────────────────────────────────

// 앱이 이 값을 확인해서, 서버가 옛 버전이면 올리지 않고 변경을 기기에 보관함 (새 필드가 조용히 버려지는 사고 방지)
const SCHEMA = 7

const SH = {
  EXPENSES : 'Expenses',
  INCOME   : 'Income',
  BUDGETS  : 'Budgets',
  DEPOSITS : 'Deposits',
  CATS     : 'Categories',
  CATS_VAR : 'Categories_Variable', // 예전 구조, 이전 데이터를 읽어서 옮길 때만 사용
  CATS_FIX : 'Categories_Fixed',    // 예전 구조, 이전 데이터를 읽어서 옮길 때만 사용
  SETTINGS : 'Settings',
  LEDGER_EXP  : 'Ledger_Expenses',   // 예진/재하/경조사/비상금/여행 장부의 지출 (ledger 열로 구분)
  LEDGER_INC  : 'Ledger_Income',
  LEDGER_CATS : 'Ledger_Categories',
  LEDGER_CARDS: 'Ledger_Cards',      // 예진/재하가 등록한 신용카드 (실적 기준액 포함)
  EVENT       : 'Event',             // 경조사통장 설정 + 비상금통장 목표 (key, value)
  V2          : 'V2'                 // 신규 설정·거래 메타데이터 (key, JSON value)
}

const LEDGERS = ['yj', 'jh', 'event', 'emergency', 'travel']

// sub는 예전 고정비 세부카테고리 열이라 값은 항상 비어 있음 (열 위치를 유지하려고 남겨둠)
const EXPENSE_COLS = ['id','date','amount','name','cat','sub','pay']
const INCOME_COLS = ['id','date','amount','name']
const DEPOSIT_COLS = ['month','yj','jh']
// pay/card는 schema 4에서 맨 뒤에 추가 (기존 열 위치 유지). 경조사 장부는 결제수단이 없어 비어 있음
const LEDGER_EXP_COLS = ['ledger','id','date','amount','name','cat','pay','card']
const LEDGER_INC_COLS = ['ledger','id','date','amount','name']
const LEDGER_CAT_COLS = ['ledger','name']
const LEDGER_CARD_COLS = ['ledger','id','name','target']

// 한 번의 업로드로 행 수가 이 비율 미만으로 줄면 오류로 보고 거부함 (빈 데이터로 덮어쓰는 사고 방지)
const SHRINK_MIN_ROWS = 10
const SHRINK_RATIO = 0.5

// ── 진입점 ────────────────────────────────────────────────────────────────

function doGet(e) {
  try {
    if (!authorized(e && e.parameter && e.parameter.key)) return json({ error: 'unauthorized' })
    return withLock(function() {
      const ss = SpreadsheetApp.getActiveSpreadsheet()
      return json({
        expenses: readRows(ss, SH.EXPENSES, EXPENSE_COLS).map(function(r){
          r.amount = Number(r.amount) || 0
          return r
        }),
        income: readRows(ss, SH.INCOME, INCOME_COLS).map(function(r){
          r.amount = Number(r.amount) || 0
          return r
        }),
        budgets: readBudgets(ss),
        deposits: readDeposits(ss),
        cats: {
          list: readSimpleList(ss, SH.CATS),
          variable: readSimpleList(ss, SH.CATS_VAR),
          fixed: readSimpleList(ss, SH.CATS_FIX)
        },
        ledgers: readLedgers(ss),
        eventCfg: readEvent(ss),
        goals: readGoals(ss),
        v2: readV2(ss),
        _schema: SCHEMA,
        _rev: readRevision(ss),
        _savedAt: readSavedAt(ss)
      })
    })
  } catch (err) {
    return json({ error: err.toString() })
  }
}

function doPost(e) {
  try {
    const D = JSON.parse(e.postData.contents)
    if (!authorized(D && D._key)) return json({ ok: false, error: 'unauthorized' })
    if (!D || !Array.isArray(D.expenses) || !Array.isArray(D.income)) {
      return json({ ok: false, error: 'bad request' })
    }

    return withLock(function() {
      const ss = SpreadsheetApp.getActiveSpreadsheet()
      const rev = readRevision(ss)
      // 구버전 앱은 GET의 _rev를 그대로 돌려보낼 수 있으므로 별도 필드로 구분한다.
      if (Object.prototype.hasOwnProperty.call(D, '_expectedRev')) {
        if (!Number.isSafeInteger(D._expectedRev) || D._expectedRev < 0) {
          return json({ ok: false, error: 'bad request' })
        }
        if (D._expectedRev !== rev) return json({ ok: false, error: 'conflict' })
      } else if (PropertiesService.getScriptProperties().getProperty('LC_REQUIRE_REVISION') === '1') {
        return json({ ok: false, error: 'upgrade' })
      }
      // 구버전 앱도 응답의 v2를 되보낼 수 있다. 신규 앱의 명시적인 저장 요청만 반영한다.
      const v2Rows = D._writeV2 === true ? serializeV2(D.v2) : null
      if (D._writeV2 === true && (!Number.isSafeInteger(D._expectedRev) || !v2Rows)) {
        return json({ ok: false, error: 'bad request' })
      }
      const expenses = D.expenses
      const income = D.income
      // 개인/경조사 장부 영역이 들어 있지 않은 업로드(옛 화면)로는 그 시트를 비우지 않음
      const flat = D.ledgers ? flatLedgers(D.ledgers) : null
      if (flat) keepAbsentLedgers(ss, D.ledgers, flat)

      if (shrinks(rowCount(ss, SH.EXPENSES), expenses.length) || shrinks(rowCount(ss, SH.INCOME), income.length) ||
          (flat && (shrinks(rowCount(ss, SH.LEDGER_EXP), flat.exp.length) || shrinks(rowCount(ss, SH.LEDGER_INC), flat.inc.length)))) {
        return json({ ok: false, error: 'shrink' })
      }

      if (flat) keepPayFromOldClients(ss, flat.exp)
      const eventCfg = D.eventCfg || readEvent(ss)
      const goals = Object.assign({}, readGoals(ss), D.goals || {})

      // shortcut: 탭 간 저장은 원자적이지 않다. 실패 즉시 복구가 필요해지면 저장 저널을 도입한다.
      // 일부 시트 저장이 실패해도 그 전에 읽은 상태로 다시 덮어쓸 수 없게 한다.
      const nextRev = rev + 1
      writeRevision(ss, nextRev)
      SpreadsheetApp.flush()
      writeRows(ss, SH.EXPENSES, expenses, EXPENSE_COLS, ['date'])
      writeRows(ss, SH.INCOME, income, INCOME_COLS, ['date'])
      writeBudgets(ss, D.budgets || {})
      writeDeposits(ss, D.deposits || {})
      writeSimpleList(ss, SH.CATS, (D.cats && D.cats.list) || [])
      if (flat) {
        writeRows(ss, SH.LEDGER_EXP, flat.exp, LEDGER_EXP_COLS, ['date'])
        writeRows(ss, SH.LEDGER_INC, flat.inc, LEDGER_INC_COLS, ['date'])
        writeRows(ss, SH.LEDGER_CATS, flat.cats, LEDGER_CAT_COLS)
        writeRows(ss, SH.LEDGER_CARDS, flat.cards, LEDGER_CARD_COLS)
      }
      // 목표값(goals)이 없는 업로드(옛 화면)는 시트에 있던 값을 유지함
      writeEvent(ss, eventCfg, goals)
      if (v2Rows) writeRows(ss, SH.V2, v2Rows, ['key', 'value'], ['key', 'value'])
      writeSavedAt(ss, D._savedAt || Date.now())

      return json({ ok: true, _schema: SCHEMA, _rev: nextRev })
    })
  } catch (err) {
    return json({ ok: false, error: err.toString() })
  }
}

// ── 공통 헬퍼 ─────────────────────────────────────────────────────────────

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON)
}

// LC_KEY가 설정돼 있으면 일치하는 요청만 통과시킴 (설정 전에는 막지 않음)
function authorized(key) {
  const expected = PropertiesService.getScriptProperties().getProperty('LC_KEY')
  return !expected || key === expected
}

// 대기 중인 시트 변경을 잠금을 풀기 전에 반영한다.
function withLock(fn) {
  const lock = LockService.getScriptLock()
  lock.waitLock(25000)
  try {
    return fn()
  } finally {
    try { SpreadsheetApp.flush() } finally { lock.releaseLock() }
  }
}

function rowCount(ss, name) {
  const sh = ss.getSheetByName(name)
  return sh ? Math.max(0, sh.getLastRow() - 1) : 0
}

function shrinks(before, after) {
  return before >= SHRINK_MIN_ROWS && after < before * SHRINK_RATIO
}

function getOrCreate(ss, name, headers) {
  let sh = ss.getSheetByName(name)
  if (!sh) {
    sh = ss.insertSheet(name)
    sh.setFrozenRows(1)
  }
  // 열이 추가된 경우(예: pay) 기존 시트의 머리글도 맞춰줌
  const cur = sh.getRange(1, 1, 1, headers.length).getValues()[0]
  if (cur.join('|') !== headers.join('|')) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#E8F0FE')
  }
  return sh
}

// textCols: 이 헤더 이름들은 시트가 날짜로 자동 변환하지 못하게 텍스트 서식을 강제함
// (구글시트가 'YYYY-MM-DD' 문자열을 날짜 타입으로 바꿔버려서 나중에 매칭 실패하는 버그 방지)
function writeRows(ss, sheetName, rows, headers, textCols) {
  const sh = getOrCreate(ss, sheetName, headers)
  const count = Math.max(sh.getLastRow() - 1, rows.length)
  if (!count) return
  const capacity = sh.getMaxRows()
  if (count + 1 > capacity) sh.insertRowsAfter(capacity, count + 1 - capacity)

  const values = rows.map(function(row) {
    return headers.map(function(h) { return row[h] == null ? '' : row[h] })
  })
  // 기존 값과 지울 끝 행을 한 번에 기록해, 행을 먼저 비운 상태에서 실패하는 구간을 없앤다.
  while (values.length < count) values.push(headers.map(function() { return '' }))
  const range = sh.getRange(2, 1, count, headers.length)

  if (rows.length && textCols && textCols.length) {
    textCols.forEach(function(col) {
      const idx = headers.indexOf(col)
      if (idx >= 0) sh.getRange(2, idx + 1, values.length, 1).setNumberFormat('@')
    })
  }
  range.setValues(values)
}

function readRows(ss, sheetName, headers) {
  const sh = ss.getSheetByName(sheetName)
  if (!sh || sh.getLastRow() < 2) return []
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues()
  return values
    .filter(function(row) { return row.some(function(c) { return c !== '' }) })
    .map(function(row) {
      const obj = {}
      headers.forEach(function(h, i) { obj[h] = row[i] })
      return obj
    })
}

// ── Budgets 시트 (month, amount) ──────────────────────────────────────────

function readBudgets(ss) {
  const rows = readRows(ss, SH.BUDGETS, ['month', 'amount'])
  const out = {}
  rows.forEach(function(r) { out[String(r.month)] = Number(r.amount) || 0 })
  return out
}

function writeBudgets(ss, budgets) {
  const rows = Object.keys(budgets).map(function(m) { return { month: m, amount: budgets[m] } })
  writeRows(ss, SH.BUDGETS, rows, ['month', 'amount'], ['month'])
}

// ── Deposits 시트 (month, yj, jh) — 공통통장에 매달 입금하는 금액 ─────────────

function readDeposits(ss) {
  const out = {}
  readRows(ss, SH.DEPOSITS, DEPOSIT_COLS).forEach(function(r) {
    out[String(r.month)] = { yj: Number(r.yj) || 0, jh: Number(r.jh) || 0 }
  })
  return out
}

function writeDeposits(ss, deposits) {
  const rows = Object.keys(deposits).map(function(m) {
    return { month: m, yj: deposits[m].yj, jh: deposits[m].jh }
  })
  writeRows(ss, SH.DEPOSITS, rows, DEPOSIT_COLS, ['month'])
}

// ── 개인(yj, jh)/경조사(event)/비상금(emergency)/여행(travel) 장부 — 한 시트에 ledger 열로 구분해서 저장 ─────────

function readLedgers(ss) {
  const out = {}
  LEDGERS.forEach(function(l) { out[l] = { expenses: [], income: [], cats: [], cards: [] } })

  readRows(ss, SH.LEDGER_EXP, LEDGER_EXP_COLS).forEach(function(r) {
    const l = String(r.ledger)
    if (!out[l]) return
    out[l].expenses.push({ id: r.id, date: r.date, amount: Number(r.amount) || 0, name: r.name, cat: r.cat, pay: String(r.pay || ''), card: String(r.card || '') })
  })
  readRows(ss, SH.LEDGER_INC, LEDGER_INC_COLS).forEach(function(r) {
    const l = String(r.ledger)
    if (!out[l]) return
    out[l].income.push({ id: r.id, date: r.date, amount: Number(r.amount) || 0, name: r.name })
  })
  readRows(ss, SH.LEDGER_CATS, LEDGER_CAT_COLS).forEach(function(r) {
    const l = String(r.ledger)
    if (out[l]) out[l].cats.push(String(r.name))
  })
  readRows(ss, SH.LEDGER_CARDS, LEDGER_CARD_COLS).forEach(function(r) {
    const l = String(r.ledger)
    if (out[l]) out[l].cards.push({ id: String(r.id), name: String(r.name), target: Number(r.target) || 0 })
  })
  return out
}

// 옛 화면(schema 3)은 pay/card를 몰라서, 거기서 수정한 지출은 이 필드가 아예 없이 올라옴.
// 그대로 쓰면 결제수단이 지워지므로, 필드가 없는 지출은 시트에 있던 값을 유지함 (새 화면은 결제수단이 없어도 빈 값을 보냄)
function keepPayFromOldClients(ss, rows) {
  const prev = {}
  readRows(ss, SH.LEDGER_EXP, LEDGER_EXP_COLS).forEach(function(r) { prev[r.ledger + '|' + r.id] = r })
  rows.forEach(function(e) {
    const p = prev[e.ledger + '|' + e.id]
    if (!p || 'pay' in e) return
    e.pay = p.pay
    e.card = p.card
  })
}

// 업로드에 들어 있지 않은 장부(새 장부를 모르는 옛 화면)는 시트에 있던 행을 그대로 유지함
function keepAbsentLedgers(ss, ledgers, flat) {
  const absent = LEDGERS.filter(function(l) { return !ledgers[l] })
  if (!absent.length) return
  function keep(sheet, cols, out) {
    readRows(ss, sheet, cols).forEach(function(r) { if (absent.indexOf(String(r.ledger)) >= 0) out.push(r) })
  }
  keep(SH.LEDGER_EXP, LEDGER_EXP_COLS, flat.exp)
  keep(SH.LEDGER_INC, LEDGER_INC_COLS, flat.inc)
  keep(SH.LEDGER_CATS, LEDGER_CAT_COLS, flat.cats)
  keep(SH.LEDGER_CARDS, LEDGER_CARD_COLS, flat.cards)
}

function flatLedgers(ledgers) {
  const exp = [], inc = [], cats = [], cards = []
  LEDGERS.forEach(function(l) {
    const b = ledgers[l] || {}
    ;(b.expenses || []).forEach(function(e) { exp.push(Object.assign({}, e, { ledger: l })) })
    ;(b.income || []).forEach(function(e) { inc.push(Object.assign({}, e, { ledger: l })) })
    ;(b.cats || []).forEach(function(name) { cats.push({ ledger: l, name: name }) })
    ;(b.cards || []).forEach(function(c) { cards.push(Object.assign({}, c, { ledger: l })) })
  })
  return { exp: exp, inc: inc, cats: cats, cards: cards }
}

// ── Event 시트 (경조사통장 설정: 목표 금액, 각자 월 입금액, 실제 잔액으로 맞춘 기준일/기준 잔액) ──

function readEventMap(ss) {
  const m = {}
  readRows(ss, SH.EVENT, ['key', 'value']).forEach(function(r) { m[String(r.key)] = r.value })
  return m
}

// 비상금통장 목표 금액. 시트에 값이 없으면 키를 빼서, 앱이 기본값을 쓰게 함 (0은 "목표 없음"으로 직접 저장한 값)
function readGoals(ss) {
  const m = readEventMap(ss)
  const out = {}
  if (m.goalEmergency !== undefined && m.goalEmergency !== '') out.emergency = Number(m.goalEmergency) || 0
  return out
}

function readEvent(ss) {
  const m = readEventMap(ss)
  return {
    target: Number(m.target) || 0,
    each: Number(m.each) || 0,
    anchor: { date: m.anchorDate ? String(m.anchorDate) : '', balance: Number(m.anchorBalance) || 0 }
  }
}

function writeEvent(ss, cfg, goals) {
  const a = cfg.anchor || {}
  const rows = [
    { key: 'target', value: cfg.target || 0 },
    { key: 'each', value: cfg.each || 0 },
    { key: 'anchorDate', value: a.date || '' },
    { key: 'anchorBalance', value: a.balance || 0 }
  ]
  if (goals && goals.emergency != null) rows.push({ key: 'goalEmergency', value: Number(goals.emergency) || 0 })
  writeRows(ss, SH.EVENT, rows, ['key', 'value'], ['value'])
}

// ── Categories 시트 (name 한 컬럼짜리 단순 리스트) ─────────────────────────

function readSimpleList(ss, sheetName) {
  return readRows(ss, sheetName, ['name']).map(function(r) { return String(r.name) })
}

function writeSimpleList(ss, sheetName, list) {
  const rows = list.map(function(name) { return { name: name } })
  writeRows(ss, sheetName, rows, ['name'])
}

// ── Settings 시트 (_savedAt과 서버 저장 버전) ──────────────────────────────

function readSavedAt(ss) {
  const sh = ss.getSheetByName(SH.SETTINGS)
  if (!sh || sh.getLastRow() < 2) return 0
  return Number(sh.getRange(2, 2).getValue()) || 0
}

function writeSavedAt(ss, savedAt) {
  const sh = getOrCreate(ss, SH.SETTINGS, ['key', 'value'])
  sh.getRange(2, 1, 1, 2).setValues([['_savedAt', savedAt]])
}

function readRevision(ss) {
  const sh = ss.getSheetByName(SH.SETTINGS)
  if (!sh || sh.getLastRow() < 3) return 0
  return Number(sh.getRange(3, 2).getValue()) || 0
}

function writeRevision(ss, rev) {
  const sh = getOrCreate(ss, SH.SETTINGS, ['key', 'value'])
  sh.getRange(3, 1, 1, 2).setValues([['_rev', rev]])
}

function readV2(ss) {
  const data = Object.create(null)
  readRows(ss, SH.V2, ['key', 'value']).forEach(function(row) {
    data[row.key] = JSON.parse(row.value)
  })
  return data
}

function serializeV2(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) return null
  const rows = Object.keys(data).map(function(key) {
    const record = data[key]
    return {key: key, value: record && typeof record === 'object' && !Array.isArray(record) ? JSON.stringify(record) : null}
  })
  return rows.every(function(row) {
    return /^[a-z]+:[a-zA-Z0-9:_-]+$/.test(row.key) && row.value && row.value.length <= 30000
  }) ? rows : null
}
