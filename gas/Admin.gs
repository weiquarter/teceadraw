/** 後台網頁 API：用後台金鑰驗證後，處理狀態總覽（含下一步檢查）、人員搜尋與操作、下一個獎項、流程與前台控制；Sheet 專用的動作一律拒絕。 */

// 控制台分頁 B 欄的列號
const CON_ROW = { CHECKED: 7, TOTAL: 8, ELIGIBLE: 9, NEXT_PRIZE: 17, ERRORS: 28 };
const SEARCH_LIMIT = 30;
// 前台超過這個秒數沒有回報，下一步檢查就提醒可能斷線
const STAGE_SILENT_SEC = 40;
const LOCK_CHECK_TTL = 30;

function adminOps_() {
  return {
    status: adminStatus_,
    search: adminSearch_,
    person: adminPerson_,
    addPerson: adminAddPerson_,
    prize: sheetOnly_,
    addPrize: sheetOnly_,
    nextPrize: adminNextPrize_,
    flow: adminFlow_,
    stage: adminStage_,
    winners: adminWinners_,
    winnerNote: adminWinnerNote_,
    check: () => dataCheck_(),
    advanced: adminAdvanced_,
  };
}

function apiAdmin_(p) {
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || String(p.k || '') !== key) return { ok: false, code: 'badKey', message: '後台連結已失效，請向系統管理者索取新連結' };
  CALLER.web = true;
  CALLER.operator = String(p.who || '').trim().slice(0, 20) || '（未填名字）';
  const ops = adminOps_();
  if (!Object.prototype.hasOwnProperty.call(ops, p.op)) return { ok: false, code: 'badAction', message: '未知的動作' };
  try {
    return ops[p.op](p);
  } catch (err) {
    log_('後台網頁：' + p.op, false, null, p.id || p.act || '', '', err);
    return { ok: false, code: 'failed', message: '執行時發生錯誤：' + (err.message || err) };
  }
}

// ── 狀態總覽 ─────────────────────────────────────────

function adminStatus_() {
  flushCheckins_();
  const state = currentState_();
  const sys = readKeyValue_(SHEET.SYSTEM);
  const con = sheet_(SHEET.CONSOLE).getRange(1, 2, CON_ROW.ERRORS, 1).getValues().map(r => r[0]);
  const num = row => Number(con[row - 1]) || 0;

  const prizes = sortedPrizes_();
  const drawn = winnerCounts_();
  const nameCount = {};
  prizes.forEach(x => { nameCount[x.name] = (nameCount[x.name] || 0) + 1; });
  const drawnOf = x => (drawn['s:' + x.sort] || 0) + (nameCount[x.name] === 1 ? (drawn['n:' + x.name] || 0) : 0);
  const undone = prizes.filter(x => x.name && x.status !== '已完成');
  const leftover = state === STATE.PREP ? leftoverCounts_() : null;

  const st = stageValues_();
  const time = v => (v instanceof Date ? v.getTime() : 0);
  const consoleSheet = sheet_(SHEET.CONSOLE);
  const checkRows = Math.max(consoleSheet.getLastRow() - 4, 1);
  const checks = consoleSheet.getRange(5, 7, checkRows, 3).getDisplayValues().filter(r => r[0] || r[1]);

  const out = {
    ok: true,
    now: Date.now(),
    build: BUILD,
    state: state,
    next: NEXT_ACTION[state],
    title: String(readKeyValue_(SHEET.SETTINGS)['活動名稱'] || ''),
    sheetUrl: SpreadsheetApp.getActive().getUrl(),
    deployed: !!sys['部署ID'],
    stats: { checked: num(CON_ROW.CHECKED), total: num(CON_ROW.TOTAL), eligible: num(CON_ROW.ELIGIBLE) },
    snapshot: {
      locked: !!sys['名單檢查碼'],
      version: Number(sys['名單版本'] || 0),
      pool: Number(sys['抽獎池人數'] || 0),
      hash: String(sys['名單檢查碼'] || ''),
      prizeChanged: sys['獎項鎖定後變更'] === '是',
    },
    winnerRows: Math.max(sheet_(SHEET.WINNERS).getLastRow() - 1, 0),
    prizes: prizes.map(x => ({
      sort: x.sort, name: x.name, desc: x.desc, qty: x.qty, mode: x.mode, status: x.status,
      drawn: drawnOf(x),
    })),
    nextPrize: String(con[CON_ROW.NEXT_PRIZE - 1] || ''),
    defaultNext: undone.length ? undone[0].name : '',
    stage: {
      active: String(st[ST.ACTIVE - 1] || ''),
      code: String(st[ST.CODE - 1] || ''),
      prize: String(st[ST.PRIZE - 1] || ''),
      page: String(st[ST.PAGE - 1] || ''),
      pending: Number(st[ST.PENDING - 1]) || 0,
      reported: time(st[ST.REPORTED - 1]),
      rejected: Number(st[ST.REJECTED - 1]) || 0,
      rejectedAt: time(st[ST.REJECTED_AT - 1]),
    },
    checks: { title: String(consoleSheet.getRange('G2').getDisplayValue()), rows: checks },
    errors10: num(CON_ROW.ERRORS),
    leftover: leftover,
  };
  out.guide = guideOf_(out, undone);
  return out;
}

// 下一步檢查：items 的 level 是 block（擋下）或 warn（提醒但可以按）；wait 是沒有按鈕、在等別人
function guideOf_(s, undone) {
  const g = { action: NEXT_ACTION[s.state], items: [], wait: [], ready: true };
  const block = (reason, fix) => g.items.push({ level: 'block', reason: reason, fix: fix });
  const warn = (reason, fix) => g.items.push({ level: 'warn', reason: reason, fix: fix });

  if (s.state === STATE.PREP) {
    if (!s.deployed) block('還沒完成初始化', '請系統管理者在 Sheet 執行「活動前 › 初始化」');
    if (s.leftover && s.leftover.winners) {
      block('得獎名單有 ' + s.leftover.winners + ' 筆舊紀錄', '到「活動準備 › 彩排」按「清除資料」');
    } else if (s.leftover && s.leftover.checkins) {
      warn(leftoverText_(s.leftover).replace(/。$/, ''),
        '按「開始報到」時可以選「保留並開始」，或請系統管理者在 Sheet 執行「進階 › 清除資料」後再按一次開始報到');
    }
  } else if (s.state === STATE.OPEN) {
    const pending = PropertiesService.getScriptProperties().getKeys().filter(k => k.indexOf(PENDING) === 0).length;
    if (pending) g.note = '還有 ' + pending + ' 筆報到正在寫入，截止時會先寫完。';
  } else if (s.state === STATE.CLOSED) {
    lockPrecheck_().forEach(x => block(x.item + (x.detail ? '：' + x.detail : ''), lockFix_(x.item)));
  } else if (s.state === STATE.LOCKED) {
    g.action = '';
    const st = s.stage;
    const silent = st.reported ? Math.round((s.now - st.reported) / 1000) : null;
    if (s.snapshot.prizeChanged) block('獎項在鎖定後被修改，前台會拒絕抽獎', '按「解除鎖定」後重新鎖定');
    if (!st.active) g.wait.push({ reason: '前台還沒開啟', fix: '請前台操作員打開前台專屬連結' });
    else if (silent == null || silent > STAGE_SILENT_SEC) g.wait.push({ reason: '前台 ' + (silent == null ? '一直' : silent + ' 秒') + '沒有回報，可能斷線', fix: '問前台操作員；前台斷線時仍可以抽' });
    else if (st.page === '主頁') g.wait.push({ reason: '前台在主頁', fix: '等前台操作員依主持人口令開始抽' });
    else g.wait.push({ reason: '前台在' + (st.page || '其他頁面'), fix: '前台抽出第一位就會自動進入「抽獎中」' });
  } else if (s.state === STATE.DRAWING) {
    g.action = '結束活動';
    if (s.stage.pending) warn('前台還有 ' + s.stage.pending + ' 筆結果沒傳上來', '等「待同步筆數」變成 0 再結束，否則這些結果不會進得獎名單');
    if (undone.length) {
      warn('還有 ' + undone.length + ' 個獎項沒抽完（' + undone.slice(0, 5).map(x => x.name).join('、') + (undone.length > 5 ? ' 等' : '') + '）',
        '不會擋下，按「結束活動」時會再列一次');
    }
    g.undone = undone.map(x => x.sort + ' / ' + x.name);
  } else if (s.state === STATE.ENDED) {
    g.action = '';
    g.note = '得獎名單可以在下面下載或列印。';
  }
  g.ready = !g.items.some(x => x.level === 'block');
  return g;
}

// 鎖定前會擋下的問題；不寫入任何東西，結果快取 30 秒
function lockPrecheck_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('lockchk');
  if (hit) return JSON.parse(hit);
  const issues = oldDrawIssues_().concat(runChecks_({ people: true, prizes: true, images: false }))
    .filter(x => x.blocksLock)
    .map(x => ({ item: x.item, detail: x.detail }));
  cache.put('lockchk', JSON.stringify(issues), LOCK_CHECK_TTL);
  return issues;
}

function lockFix_(item) {
  if (item === OLD_DRAW) return '到「活動準備 › 彩排」按「清除資料」，再重新報到';
  if (item === '工號重複') return '到 Sheet「人員」分頁找出這幾列，修正打錯的工號，或把多出來的那一列登錄狀態改成「移除」';
  if (item === '獎項資料有誤') return '到「活動準備 › 獎項」修正；已截止報到的話，要先重新開放報到';
  if (item === '獎項分頁沒有任何獎項') return '到「活動準備 › 獎項」填寫；已截止報到的話，要先重新開放報到';
  if (item.indexOf('獎項總份數超過') === 0) return '到「活動準備 › 獎項」減少數量（已截止報到的話，要先重新開放報到），或幫漏報到的人補報到';
  return '詳細內容在「資料檢查結果」，請找系統管理者';
}

// 各獎項的有效得獎人數（作廢不算），依獎項排序計數；舊資料沒有排序時用名稱
function winnerCounts_() {
  const sh = sheet_(SHEET.WINNERS);
  const last = sh.getLastRow();
  const out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, WINNER_HEADERS.length).getValues().forEach(r => {
    if (r[WC.STATUS - 1] === '作廢') return;
    const k = r[WC.SORT - 1] === '' ? 'n:' + r[WC.PRIZE - 1] : 's:' + r[WC.SORT - 1];
    out[k] = (out[k] || 0) + 1;
  });
  return out;
}

// ── 得獎名單 ─────────────────────────────────────────

// 依獎項排序，作廢的排在各獎項最後；只讀取，不動 Sheet 上的順序。持有鎖才讀，避免讀到寫一半的名單
function adminWinners_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    return readWinners_();
  } finally {
    lock.releaseLock();
  }
}

function readWinners_() {
  const sh = sheet_(SHEET.WINNERS);
  const last = sh.getLastRow();
  const desc = {};
  sortedPrizes_().forEach(x => { desc[x.sort] = x.desc; });
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, WINNER_HEADERS.length).getDisplayValues().map((r, i) => ({
    row: i + 2, time: r[WC.TIME - 1], sort: r[WC.SORT - 1], prize: r[WC.PRIZE - 1], desc: desc[r[WC.SORT - 1]] || '', seq: r[WC.SEQ - 1],
    unit: r[WC.UNIT - 1], id: r[WC.ID - 1], name: r[WC.NAME - 1], voided: r[WC.STATUS - 1] === '作廢', note: r[WC.NOTE - 1],
  })).filter(x => x.prize || x.id);
  const num = (v, none) => (v === '' || isNaN(Number(v)) ? none : Number(v));
  rows.sort((a, b) => num(a.sort, 9999) - num(b.sort, 9999) || (a.voided ? 1 : 0) - (b.voided ? 1 : 0) || num(a.seq, 0) - num(b.seq, 0));
  return { ok: true, winners: rows, audit: auditWinners_(rows) };
}

// row 要跟工號、獎項、序號都對得上才寫，避免寫到別人
function adminWinnerNote_(p) {
  const note = prepText_(p.note, 100);
  if (prepHasFormula_([note])) return { ok: false, message: '備註不能用等號開頭。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheet_(SHEET.WINNERS);
    const row = Number(p.row) || 0;
    const r = row >= 2 && row <= sh.getLastRow() ? sh.getRange(row, 1, 1, WINNER_HEADERS.length).getDisplayValues()[0] : null;
    if (!r || r[WC.ID - 1] !== String(p.id) || r[WC.PRIZE - 1] !== String(p.prize) || r[WC.SEQ - 1] !== String(p.seq)) {
      return { ok: false, code: 'stale', message: '得獎名單剛剛有變動，請按「更新」後再試一次。' };
    }
    sh.getRange(row, WC.NOTE).setNumberFormat('@').setValue(note);
    SpreadsheetApp.flush();
    log_('得獎名單備註', true, null, r[WC.PRIZE - 1] + ' ' + r[WC.ID - 1]);
    return { ok: true, message: '已儲存備註。' };
  } finally {
    lock.releaseLock();
  }
}

// ── 人員 ────────────────────────────────────────────

function readPeopleRows_() {
  const sh = sheet_(SHEET.PEOPLE);
  const last = sh.getLastRow();
  if (last < 2) return [];
  // 待寫入的報到一次讀完，不要每個人各讀一次（800 人會花上幾十秒）
  const all = PropertiesService.getScriptProperties().getProperties();
  return sh.getRange(2, 1, last - 1, PEOPLE_HEADERS.length).getDisplayValues()
    .map((r, i) => personOf_(r, i + 2, all))
    .filter(p => p.id || p.name);
}

// pending：Script Properties 的內容（整包），或沒傳時只查這一個人
function personOf_(r, row, pending) {
  const id = normId(r[PC.ID - 1]);
  let time = hhmm_(r[PC.TIME - 1]);
  if (!time && id) {
    const at = pending ? pending[PENDING + id] : PropertiesService.getScriptProperties().getProperty(PENDING + id);
    if (at) time = Utilities.formatDate(new Date(Number(at)), 'Asia/Taipei', 'HH:mm');
  }
  return {
    row: row, county: String(r[0]).trim(), dept: String(r[1]).trim(),
    unit: String(r[PC.UNIT - 1]).trim(), id: id, name: String(r[PC.NAME - 1]).trim(),
    eligible: String(r[PC.ELIGIBLE - 1]).trim(), reg: String(r[PC.REG - 1]).trim() || '既有',
    time: time, prize: String(r[PC.PRIZE - 1]).trim(),
  };
}

// 工號完全相同的排最前面，其次是工號、姓名、單位含有關鍵字的
function adminSearch_(p) {
  const q = String(p.q || '').trim();
  if (!q) return { ok: true, people: [], total: 0 };
  flushCheckins_();
  const qid = normId(q);
  const all = readPeopleRows_();
  const exact = all.filter(x => x.id === qid);
  const partial = all.filter(x => x.id !== qid &&
    ((qid.length >= 2 && x.id.indexOf(qid) >= 0) || x.name.indexOf(q) >= 0 || x.unit.indexOf(q) >= 0));
  const found = exact.concat(partial);
  return { ok: true, people: found.slice(0, SEARCH_LIMIT), total: found.length, exact: exact.length === 1 };
}

// 名單能不能改；可以改回傳空字串
function personBlock_(state, needsCheckin) {
  if (state === STATE.PREP && needsCheckin) return '還沒開始報到，要先按「開始報到」。';
  if (state === STATE.LOCKED) return '已鎖定名單，要先「解除鎖定」才能改。';
  if (state === STATE.DRAWING) return '已開始抽獎，名單不能再改。';
  if (state === STATE.ENDED) return '活動已結束。';
  return '';
}

// 補報到、取消報到、移除、恢復
function adminPerson_(p) {
  const names = { checkin: '補報到', uncheckin: '取消報到', remove: '移除人員', restore: '恢復人員' };
  const act = String(p.act || '');
  if (!names[act]) return { ok: false, code: 'badAction', message: '未知的動作' };
  const id = normId(p.id);
  if (!id) return { ok: false, message: '沒有工號' };
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let message = '';
  let row = -1;
  try {
    const why = personBlock_(currentState_(), act === 'checkin' || act === 'uncheckin');
    if (why) return { ok: false, code: 'badState', message: why };
    for (let i = 0; i < 10 && flushLocked_() > 0; i++) { /* 先寫完報到頁送來的報到 */ }
    const sh = sheet_(SHEET.PEOPLE);
    row = findPersonRow_(sh, id);
    if (row < 0) return { ok: false, message: '人員分頁找不到工號 ' + id };
    const cur = personOf_(sh.getRange(row, 1, 1, PEOPLE_HEADERS.length).getDisplayValues()[0], row);
    const who = cur.unit + ' ' + cur.name + '（' + id + '）';

    if (act === 'checkin') {
      if (cur.reg === '移除') return { ok: false, message: who + ' 已被移除，要先按「恢復」。' };
      if (cur.time) return { ok: true, message: who + ' 已於 ' + cur.time + ' 報到，不用再補。', person: cur };
      sh.getRange(row, PC.TIME).setValue(new Date());
      message = '已幫 ' + who + ' 完成報到' + (cur.eligible === '是' ? '。' : '（這個人沒有抽獎資格）。');
    } else if (act === 'uncheckin') {
      if (!cur.time) return { ok: true, message: who + ' 本來就沒有報到。', person: cur };
      sh.getRange(row, PC.TIME).clearContent();
      PropertiesService.getScriptProperties().deleteProperty(PENDING + id);
      CacheService.getScriptCache().remove('ci:' + id);
      message = '已取消 ' + who + ' 的報到。';
    } else if (act === 'remove') {
      if (cur.reg === '移除') return { ok: true, message: who + ' 已經是移除狀態。', person: cur };
      sh.getRange(row, PC.REG).setValue('移除');
      message = '已移除 ' + who + '。報到頁會顯示查無此工號，也不會進抽獎池。';
    } else {
      if (cur.reg !== '移除') return { ok: true, message: who + ' 沒有被移除。', person: cur };
      sh.getRange(row, PC.REG).setValue('既有');
      message = '已恢復 ' + who + '。';
    }
    SpreadsheetApp.flush();
    markPeopleDirty_();
    clearLockCheck_();
    log_(names[act], true, Date.now() - t0, id);
  } finally {
    lock.releaseLock();
  }
  const sh = sheet_(SHEET.PEOPLE);
  return { ok: true, message: message, person: personOf_(sh.getRange(row, 1, 1, PEOPLE_HEADERS.length).getDisplayValues()[0], row) };
}

// 依工號找列，有重複時用第一列（跟報到頁一樣）
function findPersonRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, PC.ID, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (normId(ids[i][0]) === id) return i + 2;
  return -1;
}

// 現場新增：加在人員分頁最下面，登錄狀態「現場新增」
function adminAddPerson_(p) {
  const v = {
    county: String(p.county || '').trim(), dept: String(p.dept || '').trim(),
    unit: String(p.unit || '').trim(), id: normId(p.id), name: String(p.name || '').trim(),
    eligible: String(p.eligible || '').trim(), checkin: !!p.checkin,
  };
  if (!v.unit || !v.id || !v.name) return { ok: false, message: '單位、工號、姓名都要填。' };
  if (v.eligible !== '是' && v.eligible !== '否') return { ok: false, message: '可否摸彩要選「是」或「否」。' };
  if (prepHasFormula_([v.county, v.dept, v.unit, v.id, v.name])) return { ok: false, message: '內容不能用等號開頭。' };
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const state = currentState_();
    const why = personBlock_(state, false);
    if (why) return { ok: false, code: 'badState', message: why };
    if (v.checkin && state === STATE.PREP) return { ok: false, code: 'badState', message: '還沒開始報到，不能同時完成報到。請取消勾選，或先開始報到。' };
    const sh = sheet_(SHEET.PEOPLE);
    const dup = findPersonRow_(sh, v.id);
    if (dup > 0) {
      const name = sh.getRange(dup, PC.NAME).getDisplayValue();
      return { ok: false, message: '工號 ' + v.id + ' 已經在名單上（第 ' + dup + ' 列，' + name + '）。請直接搜尋這個人。' };
    }
    const row = sh.getLastRow() + 1;
    ensureRows_(sh, row);
    sh.getRange(row, 1, 1, PC.NAME).setNumberFormat('@');
    sh.getRange(row, 1, 1, PEOPLE_HEADERS.length).setValues([[
      v.county, v.dept, v.unit, v.id, v.name, v.eligible, '現場新增', v.checkin ? new Date() : '', '',
    ]]);
    SpreadsheetApp.flush();
    markPeopleDirty_();
    clearLockCheck_();
    log_('現場新增', true, Date.now() - t0, v.id + (v.checkin ? '（同時報到）' : ''));
    const person = personOf_(sh.getRange(row, 1, 1, PEOPLE_HEADERS.length).getDisplayValues()[0], row);
    return {
      ok: true, person: person,
      message: '已新增 ' + v.unit + ' ' + v.name + '（' + v.id + '）' + (v.checkin ? '，並完成報到。' : '。請他自己掃 QR code 報到。'),
    };
  } finally {
    lock.releaseLock();
  }
}

// 寫進控制台「下一個要抽的獎項」，前台回主頁時生效；空白＝照排序
function adminNextPrize_(p) {
  const name = String(p.name || '').trim();
  if (currentState_() === STATE.ENDED) return { ok: false, code: 'badState', message: '活動已結束。' };
  if (name) {
    const prize = readPrizes_().filter(x => x.name === name)[0];
    if (!prize) return { ok: false, message: '找不到獎項「' + name + '」。' };
    if (prize.status === '已完成') return { ok: false, message: '「' + name + '」已經抽完了。' };
  }
  sheet_(SHEET.CONSOLE).getRange(CON_ROW.NEXT_PRIZE, 2).setValue(name);
  log_('指定下一個獎項', true, null, name || '（照排序）');
  return { ok: true, message: name ? '下一個要抽「' + name + '」，前台回主頁時生效。' : '已改回照排序。' };
}

// ── 流程、前台 ───────────────────────────────────────

function adminFlow_(p) {
  switch (p.act) {
    case 'start': return startCheckin_(!!p.confirm);
    case 'close': return closeCheckin_();
    case 'reopen': return reopenCheckin_();
    case 'back': return backToPrep_();
    case 'lock': return lockPool_();
    case 'unlock': return unlockPool_();
    case 'end': return endEvent_();
    case 'sort': return sheetOnly_();
    default: return { ok: false, code: 'badAction', message: '未知的動作' };
  }
}

function adminStage_(p) {
  if (p.act === 'home') return forceHome_();
  if (p.act === 'switch') return forceSwitch_(p.code, !!p.confirm);
  return { ok: false, code: 'badAction', message: '未知的動作' };
}

// 模擬全員報到、清除資料只能在 Sheet 選單執行
function adminAdvanced_() {
  return sheetOnly_();
}
