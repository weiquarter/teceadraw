/** 辨認這份 Sheet 是不是從別份複製來的；副本執行初始化時，清掉從原本那份帶來的部署、資料夾與活動資料。 */

// 記下的試算表 ID 跟現在不同，就是副本；沒有記錄時無法判斷，當作不是
function isCopy_() {
  const saved = String(sysGet_('試算表ID') || '');
  return !!saved && saved !== SpreadsheetApp.getActive().getId();
}

function recordSheetId_() {
  if (!sysGet_('試算表ID')) sysSet_('試算表ID', SpreadsheetApp.getActive().getId());
}

// 副本還沒初始化時的說明；不是副本回傳 null
function copyError_() {
  if (!isCopy_()) return null;
  return {
    ok: false, code: 'copy', title: '這份 Sheet 是副本',
    message: '請先由系統管理者執行「摸彩系統 › 活動前 › 初始化」，設定成新活動後才能使用。\n如果這是備份檔，只看內容就好，不用初始化。',
  };
}

// 打開 Sheet 時執行：只記錄或提醒，不清任何資料
function checkCopyOnOpen_() {
  recordSheetId_();
  if (isCopy_()) SpreadsheetApp.getActive().toast('要辦新活動，請先執行「摸彩系統 › 活動前 › 初始化」。如果是備份檔，只看內容就好。', '這份 Sheet 是副本', 30);
}

// 初始化副本前的詢問；取消回傳 false
function setupCopyDialog_() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.alert('這份 Sheet 是副本，要設定成新活動嗎？',
    '會清除這份副本裡的報到時間、得獎名單和操作紀錄，並改用自己的連結與資料夾。原本那份不受影響。\n\n' +
    '名單、獎項和活動設定要一起清空嗎？\n' +
    '「是」：全部清空，適合新活動或給其他單位使用。\n' +
    '「否」：保留名單、獎項和活動設定。圖片要重新上傳。\n' +
    '「取消」：什麼都不做。如果這是備份檔，請按取消。', ui.ButtonSet.YES_NO_CANCEL);
  if (a !== ui.Button.YES && a !== ui.Button.NO) return false;
  resetCopy_(a === ui.Button.YES);
  return true;
}

// 試算表 ID 最後才寫入，中途失敗時仍是副本，可以重做一次
function resetCopy_(clearAll) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (!isCopy_()) return;
    clearEventData_();
    clearBelowHeader_(SHEET.LOG, 1, LOG_HEADERS.length);
    const con = sheet_(SHEET.CONSOLE);
    con.getRange(CON_ROW.NEXT_PRIZE, 2).clearContent();
    writeCheckResults_('尚未檢查', []);
    if (clearAll) {
      clearBelowHeader_(SHEET.PEOPLE, 1, PEOPLE_HEADERS.length);
      clearBelowHeader_(SHEET.PRIZES, 1, PRIZE_HEADERS.length);
      const sh = sheet_(SHEET.SETTINGS);
      const defaults = settingRows_();
      sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues().forEach((r, i) => {
        const d = defaults.filter(x => x[0] === String(r[0]).trim())[0];
        if (d && d[0] !== '前端網址') sh.getRange(i + 2, 2).setValue(d[1]);
      });
    }
    ['部署ID', '素材資料夾ID', '備份資料夾ID', '名單版本'].forEach(k => sysSet_(k, ''));
    // 避免跟原本那份放在同一個資料夾時，用到同名的素材與備份
    sysSet_('獨立資料夾', '是');
    const props = PropertiesService.getScriptProperties();
    ['STAGE_KEY', 'ADMIN_KEY', 'PREP_KEY'].forEach(k => props.deleteProperty(k));
    SpreadsheetApp.flush();
    sysSet_('試算表ID', SpreadsheetApp.getActive().getId());
    invalidateConfig_();
    markPeopleDirty_();
    clearLockCheck_();
    log_('副本設定成新活動', true, null, clearAll ? '全部清空' : '保留名單、獎項與設定');
  } finally {
    lock.releaseLock();
  }
}
