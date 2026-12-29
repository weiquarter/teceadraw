/** 「摸彩系統」選單、編輯時清快取，以及活動流程的動作：開始／退回準備中／截止／重新開放報到、鎖定／解除、整理得獎名單、結束活動。邏輯函式回傳結果，選單與後台網頁共用。 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('摸彩系統')
    .addItem('產生連結', 'menuLinks')
    .addSeparator()
    .addSubMenu(ui.createMenu('進階')
      .addItem('初始化', 'menuInit')
      .addItem('重新產生前台連結', 'menuRegenStageKey')
      .addItem('重新產生後台連結', 'menuRegenAdminKey')
      .addSeparator()
      .addSubMenu(ui.createMenu('備用操作（後台網頁打不開時用）')
        .addItem('開始報到', 'menuStartCheckin')
        .addItem('退回準備中', 'menuBackToPrep')
        .addItem('截止報到', 'menuCloseCheckin')
        .addItem('重新開放報到', 'menuReopenCheckin')
        .addItem('鎖定名單', 'menuLock')
        .addItem('解除鎖定', 'menuUnlock')
        .addItem('結束活動', 'menuEnd')
        .addSeparator()
        .addItem('強制前台回主頁', 'menuForceHome')
        .addItem('強制切換前台', 'menuForceSwitch')
        .addSeparator()
        .addItem('整理得獎名單', 'menuSortWinners')
        .addItem('清除資料', 'menuClearData')))
    .addToUi();
  // 只有檢視權限時不能寫入，選單照樣要出現
  try { checkCopyOnOpen_(); } catch (err) { console.error(err); }
}

// 直接在 Sheet 打字時，讓 API 的快取知道要重讀；鎖定後改獎項要標記
function onEdit(e) {
  const name = e && e.range && e.range.getSheet().getName();
  if (name === SHEET.PEOPLE) {
    markPeopleDirty_();
    clearLockCheck_();
  } else if (name === SHEET.SETTINGS) {
    invalidateConfig_();
  } else if (name === SHEET.PRIZES) {
    refreshPrizeChanged_();
    clearLockCheck_();
  }
}

// 跟鎖定時的檢查碼比對，改回原樣就會解除警告
function refreshPrizeChanged_() {
  const state = currentState_();
  if (state === STATE.LOCKED || state === STATE.DRAWING) {
    sysSet_('獎項鎖定後變更', prizeHash_(readPrizes_()) === String(sysGet_('獎項檢查碼')) ? '' : '是');
  }
}

// 選單顯示邏輯函式的結果
function showResult_(r) {
  const ui = SpreadsheetApp.getUi();
  ui.alert(r.title || '', r.message || '', ui.ButtonSet.OK);
}

// 備用操作執行前先確認，避免誤觸
function confirmMenu_(name, detail) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert('確定要「' + name + '」？', detail, ui.ButtonSet.OK_CANCEL) === ui.Button.OK;
}

// ── 開始報到 ─────────────────────────────────────────

function menuStartCheckin() {
  if (!confirmMenu_('開始報到', '員工就可以掃 QR code 報到，名單不能再整批修改。')) return;
  const ui = SpreadsheetApp.getUi();
  let r = startCheckin_(false);
  if (r.code === 'leftover') {
    const a = ui.alert(r.title,
      r.message + '\n\n按「是」打開清除畫面，清除完成後請再按一次「開始報到」。\n按「否」保留資料，直接開始報到。',
      ui.ButtonSet.YES_NO_CANCEL);
    if (a === ui.Button.YES) { menuClearData(); return; }
    if (a !== ui.Button.NO) return;
    r = startCheckin_(true);
  }
  showResult_(r);
}

// keepLeftover 為 true 時，不再提醒彩排留下的資料
function startCheckin_(keepLeftover) {
  const copy = copyError_();
  if (copy) return copy;
  if (!sysGet_('部署ID')) {
    return { ok: false, code: 'notInit', title: '還沒完成部署設定', message: '請先由系統管理者執行「摸彩系統 › 進階 › 初始化」。' };
  }
  const bad = stateError_(STATE.PREP, '開始報到');
  if (bad) return bad;
  const left = leftoverCounts_();
  if (left.winners) {
    return {
      ok: false, code: 'mustClear', title: '要先清除之前的抽獎紀錄',
      message: '得獎名單有 ' + left.winners + ' 筆舊紀錄，會影響正式抽獎。\n請先' + (CALLER.web ? '到「活動準備 › 彩排」按「清除資料」' : '執行「進階 › 備用操作 › 清除資料」') + '，再按一次「開始報到」。',
    };
  }
  if (!keepLeftover) {
    if (left.checkins) {
      return {
        ok: false, code: 'leftover', title: '偵測到之前留下的資料', leftover: left,
        message: leftoverText_(left) + (CALLER.web
          ? '\n\n可以「保留並開始」，或先到「活動準備 › 彩排」按「清除資料」，再按一次「開始報到」。'
          : '要先清除嗎？'),
      };
    }
  }
  const t = transition_(STATE.PREP, STATE.OPEN, '開始報到', () => {
    protectWarning_(SHEET.PEOPLE, '摸彩系統：報到中，請勿刪列或排序');
  });
  if (!t.ok) return t;
  rebuildMap_();
  return { ok: true, title: '已開始報到', message: '報到頁已開放。\n提醒：人員分頁不刪列、不排序，新增一律加在最下面。' };
}

// ── 退回準備中 ───────────────────────────────────────

function menuBackToPrep() {
  const ui = SpreadsheetApp.getUi();
  const bad = stateError_(STATE.OPEN, '退回準備中');
  if (bad) { showResult_(bad); return; }
  const r = ui.alert('退回準備中？', '員工會暫時不能報到，掃 QR code 會看到「系統準備中」。已經報到的紀錄會保留。', ui.ButtonSet.OK_CANCEL);
  if (r === ui.Button.OK) showResult_(backToPrep_());
}

// 太早開始報到時使用；已報到的紀錄保留
function backToPrep_() {
  const bad = stateError_(STATE.OPEN, '退回準備中');
  if (bad) return bad;
  const t = transition_(STATE.OPEN, STATE.PREP, '退回準備中', () => {
    // 先把還沒寫進 Sheet 的報到寫完，紀錄才不會漏
    for (let i = 0; i < 10 && flushLocked_() > 0; i++) { /* 直到沒有待寫入 */ }
    removeSystemProtections_();
  });
  if (!t.ok) return t;
  const n = leftoverCounts_().checkins;
  return {
    ok: true, title: '已退回準備中',
    message: '員工掃 QR code 會看到「系統準備中」。' + (n ? '\n已經報到的 ' + n + ' 人紀錄都還在。再按「開始報到」時選「保留並開始」，他們不用重新報到。' : ''),
  };
}

// ── 截止報到 ─────────────────────────────────────────

function menuCloseCheckin() {
  if (!confirmMenu_('截止報到', '員工就不能再報到。')) return;
  showResult_(closeCheckin_());
}

function closeCheckin_() {
  const bad = stateError_(STATE.OPEN, '截止報到');
  if (bad) return bad;
  const t = transition_(STATE.OPEN, STATE.CLOSED, '截止報到', () => {
    // 先把還沒寫進 Sheet 的報到全部寫完，再切狀態
    for (let i = 0; i < 10 && flushLocked_() > 0; i++) { /* 直到沒有待寫入 */ }
  });
  if (!t.ok) return t;
  const issues = runChecks_({ people: false, prizes: true });
  writeCheckResults_('截止報到時的獎項檢查', issues);
  return {
    ok: true, title: '已截止報到', issues: issues,
    message: '已報到的人仍可查詢自己的報到狀態，未報到的人會看到「報到已截止」。\n\n' +
      checkSummary_(issues, '獎項檢查') + '\n\n下一步：' + (CALLER.web ? NEXT_ACTION : NEXT_STEP)[STATE.CLOSED],
  };
}

// ── 重新開放報到 ─────────────────────────────────────

function menuReopenCheckin() {
  if (!confirmMenu_('重新開放報到', '員工又可以報到。')) return;
  showResult_(reopenCheckin_());
}

// 不小心截止時，回到報到中讓員工繼續自己報到；鎖定後要先解除鎖定
function reopenCheckin_() {
  const state = currentState_();
  if (state === STATE.LOCKED) {
    return { ok: false, code: 'badState', title: '現在不能「重新開放報到」', message: '已鎖定名單，要先「解除鎖定」，才能重新開放報到。' };
  }
  const bad = stateError_(STATE.CLOSED, '重新開放報到');
  if (bad) return bad;
  const t = transition_(STATE.CLOSED, STATE.OPEN, '重新開放報到');
  if (!t.ok) return t;
  rebuildMap_();
  return { ok: true, title: '已重新開放報到', message: '回到「報到中」，員工可以繼續掃 QR code 報到。報到時間到了再按一次「截止報到」。' };
}

// ── 鎖定名單 ─────────────────────────────────────────

function menuLock() {
  if (!confirmMenu_('鎖定名單', '抽獎名單和獎項會固定下來，前台就可以開始抽獎。')) return;
  showResult_(lockPool_());
}

function lockPool_() {
  const bad = stateError_(STATE.CLOSED, '鎖定名單');
  if (bad) return bad;
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let result;
  try {
    result = lockLocked_();
  } catch (err) {
    log_('鎖定名單', false, Date.now() - t0, '', '', err);
    throw err;
  } finally {
    lock.releaseLock();
  }
  writeCheckResults_('鎖定名單時的檢查', result.issues);
  if (!result.ok) {
    log_('鎖定名單', false, Date.now() - t0, '', '', result.reason);
    return {
      ok: false, code: 'lockBlocked', title: '沒有鎖定', issues: result.issues,
      message: result.reason + '\n\n詳細內容在' + (CALLER.web ? '「資料檢查結果」' : '控制台右側的「資料檢查結果」') + '。修正後再按一次「鎖定名單」。',
    };
  }
  log_('鎖定名單', true, Date.now() - t0, '版本 ' + result.version + '，抽獎池 ' + result.pool + ' 人');
  return {
    ok: true, title: '已鎖定名單', issues: result.issues,
    message: '名單版本：' + result.version + '\n抽獎池：' + result.pool + ' 人\n獎項：' + result.prizeCount + ' 項，共 ' + result.qty + ' 份\n\n' +
      '獎項與人員分頁已加上修改警告。前台會在幾秒內自動載入名單，請前台按 ? 確認版本號跟' + (CALLER.web ? '這裡' : '控制台') + '一致。',
  };
}

const OLD_DRAW = '還有之前的抽獎紀錄';

// 鎖定時得獎名單與操作紀錄都要是空的，舊紀錄才不會混進這次抽獎
function oldDrawIssues_() {
  const n = Math.max(sheet_(SHEET.WINNERS).getLastRow() - 1, appliedOps_().length, 0);
  return n ? [{ level: '錯誤', item: OLD_DRAW, detail: '要先清除資料', blocksLock: true }] : [];
}

// 呼叫前要持有 Script Lock
function lockLocked_() {
  if (currentState_() !== STATE.CLOSED) return { ok: false, issues: [], reason: '狀態已經被別人改成「' + currentState_() + '」。' };
  for (let i = 0; i < 10 && flushLocked_() > 0; i++) { /* 寫完截止前最後幾筆 */ }
  const issues = oldDrawIssues_().concat(runChecks_({ people: true, prizes: true }));
  const blocking = issues.filter(x => x.blocksLock);
  if (blocking.length) {
    return { ok: false, issues: issues, reason: '有 ' + blocking.length + ' 個問題要先處理：\n・' + blocking.map(x => x.item).join('\n・') };
  }

  const pool = buildPool_();
  const prizes = readPrizes_();
  const snap = sheet_(SHEET.SNAPSHOT);
  snap.clearContents();
  snap.getRange(1, 1, 1, SNAPSHOT_HEADERS.length).setValues([SNAPSHOT_HEADERS]);
  snap.getRange('A:D').setNumberFormat('@');
  const win = sheet_(SHEET.WINNERS);
  [WC.PRIZE, WC.UNIT, WC.ID, WC.NAME].forEach(c => win.getRange(2, c, win.getMaxRows() - 1, 1).setNumberFormat('@'));
  if (pool.length) snap.getRange(2, 1, pool.length, SNAPSHOT_HEADERS.length).setValues(pool.map(p => [p.id, p.unit, p.name, p.display]));

  const prizeSheet = sheet_(SHEET.PRIZES);
  prizes.forEach(p => prizeSheet.getRange(p.row, PZ.STATUS).setValue('未抽'));

  const version = Number(sysGet_('名單版本') || 0) + 1;
  sysSet_('名單版本', version);
  sysSet_('名單檢查碼', poolHash_(pool));
  sysSet_('獎項檢查碼', prizeHash_(prizes));
  sysSet_('抽獎池人數', pool.length);
  sysSet_('鎖定時間', new Date());
  sysSet_('獎項鎖定後變更', '');
  protectWarning_(SHEET.PRIZES, '摸彩系統：已鎖定名單，修改獎項要先解除鎖定');
  protectWarning_(SHEET.PEOPLE, '摸彩系統：報到中，請勿刪列或排序');
  sysSet_('系統狀態', STATE.LOCKED);
  SpreadsheetApp.flush();
  invalidateConfig_();
  return {
    ok: true, issues: issues, version: version, pool: pool.length,
    prizeCount: prizes.length, qty: prizes.reduce((a, p) => a + p.qty, 0),
  };
}

// ── 解除鎖定 ─────────────────────────────────────────

function menuUnlock() {
  if (!confirmMenu_('解除鎖定', '前台會暫時不能抽獎，要重新鎖定名單才能開始。')) return;
  showResult_(unlockPool_());
}

function unlockPool_() {
  if (currentState_() === STATE.DRAWING) {
    return { ok: false, code: 'badState', title: '不能解除鎖定', message: '前台已經抽出第一位，名單不能再改。' };
  }
  const bad = stateError_(STATE.LOCKED, '解除鎖定');
  if (bad) return bad;
  if (appliedOps_().length) return { ok: false, code: 'badState', title: '不能解除鎖定', message: '前台已經抽出得獎人，名單不能再改。' };
  const t = transition_(STATE.LOCKED, STATE.CLOSED, '解除鎖定', () => {
    if (appliedOps_().length) throw new Error('前台已經抽出得獎人，不能解除鎖定');
    sheet_(SHEET.PRIZES).getProtections(SpreadsheetApp.ProtectionType.SHEET)
      .filter(p => p.getDescription().indexOf('摸彩系統') === 0)
      .forEach(p => p.remove());
    sheet_(SHEET.SNAPSHOT).clearContents();
    sysSet_('名單檢查碼', '');
    sysSet_('獎項檢查碼', '');
    sysSet_('抽獎池人數', '');
    sysSet_('獎項鎖定後變更', '');
    clearBelowHeader_(SHEET.PRIZES, PZ.STATUS, 1);
  });
  if (!t.ok) return t;
  return { ok: true, title: '已解除鎖定', message: '回到「已截止」。可以修改人員與獎項，改完再按「鎖定名單」。' };
}

// ── 整理得獎名單 ─────────────────────────────────────

function menuSortWinners() {
  showResult_(sortWinners_());
}

function sortWinners_() {
  const t0 = Date.now();
  const sh = sheet_(SHEET.WINNERS);
  const last = sh.getLastRow();
  if (last < 3) return { ok: true, title: '不需要整理', message: '得獎名單少於兩筆，不需要整理。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const range = sh.getRange(2, 1, last - 1, WINNER_HEADERS.length);
    const rows = range.getValues();
    const sortOf = r => (r[WC.SORT - 1] === '' || isNaN(Number(r[WC.SORT - 1])) ? 9999 : Number(r[WC.SORT - 1]));
    const key = r => [sortOf(r), r[WC.STATUS - 1] === '作廢' ? 1 : 0, Number(r[WC.SEQ - 1]) || 0];
    rows.sort((a, b) => {
      const ka = key(a), kb = key(b);
      for (let i = 0; i < ka.length; i++) if (ka[i] !== kb[i]) return ka[i] - kb[i];
      return 0;
    });
    range.setValues(rows);
    SpreadsheetApp.flush();
    log_('整理得獎名單', true, Date.now() - t0, rows.length + ' 筆');
  } finally {
    lock.releaseLock();
  }
  return {
    ok: true, title: '已整理',
    message: '依獎項排序，作廢的排在各獎項最後。' + (CALLER.web ? '到 Sheet 的「得獎名單」分頁按 Ctrl+P 就能列印。' : '可以直接按 Ctrl+P 列印。'),
  };
}

// ── 結束活動 ─────────────────────────────────────────

function menuEnd() {
  const ui = SpreadsheetApp.getUi();
  const bad = stateError_(STATE.DRAWING, '結束活動');
  if (bad) { showResult_(bad); return; }
  const r = ui.alert('確定要結束活動？',
    '結束後：報到頁顯示「活動已結束」、所有公開 API 不再回傳資料、前台專屬連結失效。\n這個動作不能復原。', ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  showResult_(endEvent_());
}

function endEvent_() {
  const bad = stateError_(STATE.DRAWING, '結束活動');
  if (bad) return bad;
  const t = transition_(STATE.DRAWING, STATE.ENDED, '結束活動', () => {
    PropertiesService.getScriptProperties().deleteProperty('STAGE_KEY');
  });
  if (!t.ok) return t;
  return {
    ok: true, title: '活動已結束',
    message: CALLER.web ? '得獎名單可以在下面下載或列印。' : '列印前請先按「整理得獎名單」。',
  };
}

// ── 共用 ────────────────────────────────────────────

// 切換狀態；等鎖期間狀態被別人改掉就不執行
function transition_(from, to, actionName, extra) {
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (currentState_() !== from) {
      return { ok: false, code: 'changed', title: '這次沒有執行', message: '狀態已經被別人改成「' + currentState_() + '」，這次沒有執行。' };
    }
    if (extra) extra();
    sysSet_('系統狀態', to);
    clearLockCheck_();
    SpreadsheetApp.flush();
    invalidateConfig_();
    log_(actionName, true, Date.now() - t0, from + ' → ' + to);
    return { ok: true };
  } catch (err) {
    log_(actionName, false, Date.now() - t0, '', '', err);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function protectWarning_(sheetName, description) {
  const sh = sheet_(sheetName);
  const exists = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).some(p => p.getDescription().indexOf('摸彩系統') === 0);
  if (!exists) sh.protect().setWarningOnly(true).setDescription(description);
}

function removeSystemProtections_() {
  [SHEET.PEOPLE, SHEET.PRIZES].forEach(name => {
    sheet_(name).getProtections(SpreadsheetApp.ProtectionType.SHEET)
      .filter(p => p.getDescription().indexOf('摸彩系統') === 0)
      .forEach(p => p.remove());
  });
}

// 彩排留下的資料筆數：人員分頁的報到時間、得獎名單；會讀整欄報到時間，只在準備中呼叫
function leftoverCounts_() {
  const people = sheet_(SHEET.PEOPLE);
  const last = people.getLastRow();
  const checkins = last >= 2 ? people.getRange(2, PC.TIME, last - 1, 1).getValues().filter(r => r[0] !== '').length : 0;
  const winners = Math.max(sheet_(SHEET.WINNERS).getLastRow() - 1, 0);
  return { checkins: checkins, winners: winners };
}

function leftoverText_(left) {
  const parts = [];
  if (left.checkins) parts.push('人員分頁有 ' + left.checkins + ' 筆報到時間');
  if (left.winners) parts.push('得獎名單有 ' + left.winners + ' 筆');
  return parts.join('、') + '，可能是彩排留下的，或退回準備中之前報到的。';
}
