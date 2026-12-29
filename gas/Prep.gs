/** 活動準備網頁 API：用準備金鑰驗證後，處理活動資訊、名單匯入與修改、獎項、圖片上傳、資料檢查、連結與彩排。 */

const PREP_MAX_PEOPLE = 3000;
const PREP_MAX_PRIZES = 200;
const PREP_MAX_IMAGE = 4 * 1024 * 1024;

// 網頁可以改的設定；陣列是限定的選項，數字是字數上限
function prepSettingRules_() {
  return {
    '活動名稱': 40, '副標題': 60,
    '配色主題': Object.keys(PALETTE_IDS),
    '拉霸樣式': ['A 跳字', 'B 直向轉輪', 'C 翻牌'],
    '前台顯示活動名稱': ['是', '否'],
    '獎項頁與抽獎頁顯示 Logo': ['是', '否'],
    '提示_報到成功': 40, '提示_具抽獎資格': 40, '提示_無抽獎資格': 40, '提示_報到已截止': 40,
    '提示_查無工號': 40, '提示_系統準備中': 40, '提示_活動已結束': 40, '提示_請截圖': 40,
  };
}

function prepOps_() {
  return {
    load: prepLoad_,
    settings: prepSettings_,
    importPeople: prepImportPeople_,
    person: prepPerson_,
    prizes: prepPrizes_,
    upload: prepUpload_,
    clearImage: prepClearImage_,
    image: prepImage_,
    check: () => dataCheck_(),
    links: prepLinks_,
    rehearse: prepRehearse_,
  };
}

function apiPrep_(p) {
  const key = PropertiesService.getScriptProperties().getProperty('PREP_KEY');
  if (!key || String(p.k || '') !== key) return { ok: false, code: 'badKey', message: '活動準備連結已失效，請向系統管理者索取新連結' };
  CALLER.web = true;
  CALLER.operator = String(p.who || '').trim().slice(0, 20) || '（未填名字）';
  const ops = prepOps_();
  if (!Object.prototype.hasOwnProperty.call(ops, p.op)) return { ok: false, code: 'badAction', message: '未知的動作' };
  try {
    return ops[p.op](p);
  } catch (err) {
    log_('活動準備：' + p.op, false, null, '', '', err);
    return { ok: false, code: 'failed', message: '執行時發生錯誤：' + (err.message || err) };
  }
}

function prepKey_() {
  return propKey_('PREP_KEY');
}

// ── 讀取 ────────────────────────────────────────────

function prepLoad_() {
  const state = currentState_();
  const prizes = sortedPrizes_();
  const con = sheet_(SHEET.CONSOLE);
  return {
    ok: true, build: BUILD, state: state,
    deployed: !!sysGet_('部署ID'),
    settings: prepReadSettings_(),
    people: prepPeopleList_(),
    prizes: prizes.map(prepPrizeOut_), prizeHash: prizeHash_(prizes),
    images: prepImages_(),
    leftover: leftoverCounts_(),
    checks: {
      title: String(con.getRange('G2').getDisplayValue()),
      rows: con.getRange(5, 7, Math.max(con.getLastRow() - 4, 1), 3).getDisplayValues().filter(r => r[0] || r[1]),
    },
  };
}

function prepReadSettings_() {
  const sh = sheet_(SHEET.SETTINGS);
  const last = sh.getLastRow();
  const wanted = Object.keys(prepSettingRules_()).concat(Object.keys(IMAGE_SETTINGS).map(k => IMAGE_SETTINGS[k]), ['主色', '輔色', '背景色', '文字色']);
  const out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(r => {
    const k = String(r[0]).trim();
    if (wanted.indexOf(k) >= 0) out[k] = String(r[1]).trim();
  });
  return out;
}

function prepPeopleList_() {
  return readPeopleRows_().map(x => ({
    row: x.row, county: x.county, dept: x.dept, unit: x.unit, id: x.id, name: x.name, eligible: x.eligible, reg: x.reg,
  }));
}

function prepPrizeOut_(x) {
  return { name: x.name, desc: x.desc, qty: x.qty, photo: x.photo, mode: x.mode };
}

function prepImages_() {
  const folderId = sysGet_('素材資料夾ID');
  const out = [];
  if (!folderId) return out;
  const it = DriveApp.getFolderById(folderId).getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getMimeType().indexOf('image/') === 0) out.push({ id: f.getId(), key: photoKey_(f.getName()) });
  }
  return out;
}

// ── 共用 ────────────────────────────────────────────

// 持有 Script Lock 後確認階段再執行；allowed 以外的階段回傳說明
function prepWrite_(allowed, what, fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const state = currentState_();
    if (allowed.indexOf(state) < 0) {
      return { ok: false, code: 'badState', state: state, message: '目前是「' + state + '」，不能再改' + what + '。' };
    }
    return fn(state);
  } finally {
    lock.releaseLock();
  }
}

function prepText_(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max || 100);
}

// 等號開頭會被試算表當成公式
function prepHasFormula_(values) {
  return values.some(v => /^[=＝]/.test(v));
}

function prepWriteSetting_(key, value) {
  const sh = sheet_(SHEET.SETTINGS);
  const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim());
  const i = keys.indexOf(key);
  const row = i >= 0 ? i + 1 : sh.getLastRow() + 1;
  if (i < 0) sh.getRange(row, 1).setValue(key);
  // 純文字格式，日期之類的內容才不會被自動轉換
  sh.getRange(row, 2).setNumberFormat('@').setValue(value);
}

// ── 活動資訊 ─────────────────────────────────────────

function prepSettings_(p) {
  const values = p.values || {};
  const rules = prepSettingRules_();
  const keys = Object.keys(values);
  const clean = {};
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (!Object.prototype.hasOwnProperty.call(rules, k)) return { ok: false, message: '不能從網頁修改「' + k + '」。' };
    const rule = rules[k];
    const v = prepText_(values[k], Array.isArray(rule) ? 40 : rule);
    if (Array.isArray(rule) && rule.indexOf(v) < 0) return { ok: false, message: '「' + k + '」的選項不對。' };
    if (k !== '副標題' && !v) return { ok: false, message: '「' + k.replace('提示_', '') + '」不能空白。' };
    if (prepHasFormula_([v])) return { ok: false, message: '「' + k.replace('提示_', '') + '」不能用等號開頭。' };
    clean[k] = v;
  }
  return prepWrite_([STATE.PREP, STATE.OPEN, STATE.CLOSED], '活動資訊', () => {
    keys.forEach(k => prepWriteSetting_(k, clean[k]));
    SpreadsheetApp.flush();
    invalidateConfig_();
    log_('修改活動資訊', true, null, keys.join('、'));
    return { ok: true, message: '已儲存活動資訊。', settings: prepReadSettings_() };
  });
}

// ── 名單 ────────────────────────────────────────────

function prepCleanPerson_(x) {
  return {
    county: prepText_(x.county), dept: prepText_(x.dept), unit: prepText_(x.unit),
    id: normId(x.id).slice(0, 40), name: prepText_(x.name), eligible: prepText_(x.eligible),
  };
}

function prepPersonError_(v) {
  if (!v.unit || !v.id || !v.name) return '單位、工號、姓名都要填';
  if (v.eligible !== '是' && v.eligible !== '否') return '可否摸彩要是「是」或「否」';
  if (prepHasFormula_([v.county, v.dept, v.unit, v.id, v.name])) return '內容不能用等號開頭';
  return '';
}

// mode：replace 整份換掉（先備份）、merge 加入新的人並更新已在名單上的人
function prepImportPeople_(p) {
  const list = (Array.isArray(p.people) ? p.people : []).map(prepCleanPerson_);
  if (!list.length) return { ok: false, message: '沒有可以匯入的人。' };
  if (list.length > PREP_MAX_PEOPLE) return { ok: false, message: '一次最多匯入 ' + PREP_MAX_PEOPLE + ' 人。' };
  if (p.mode !== 'replace' && p.mode !== 'merge') return { ok: false, message: '未知的匯入方式。' };
  const seen = {};
  for (let i = 0; i < list.length; i++) {
    const why = prepPersonError_(list[i]);
    if (why) return { ok: false, message: '第 ' + (i + 1) + ' 筆（' + (list[i].name || list[i].id || '空白') + '）：' + why + '。沒有匯入任何人。' };
    if (seen[list[i].id]) return { ok: false, message: '工號 ' + list[i].id + ' 重複。沒有匯入任何人。' };
    seen[list[i].id] = true;
  }

  return prepWrite_([STATE.PREP], '名單', () => {
    const t0 = Date.now();
    const sh = sheet_(SHEET.PEOPLE);
    const rowOut = (v, reg) => [v.county, v.dept, v.unit, v.id, v.name, v.eligible, reg];
    const cols = PC.REG;
    const last = sh.getLastRow();
    let rows = [];
    let added = 0;
    let updated = 0;
    let removed = 0;
    let backup = '';

    if (p.mode === 'replace') {
      const left = leftoverCounts_();
      if (left.checkins || left.winners) return { ok: false, code: 'leftover', message: leftoverText_(left) + '\n請先到「彩排」清除資料，再換名單。' };
      if (last >= 2) backup = backupSheet_();
      rows = list.map(v => rowOut(v, '既有'));
      added = rows.length;
    } else {
      rows = last >= 2 ? sh.getRange(2, 1, last - 1, cols).getDisplayValues() : [];
      const at = {};
      rows.forEach((r, i) => { const id = normId(r[PC.ID - 1]); if (id && !(id in at)) at[id] = i; });
      list.forEach(v => {
        if (!(v.id in at)) { rows.push(rowOut(v, '既有')); added++; return; }
        const old = rows[at[v.id]];
        const reg = String(old[PC.REG - 1]).trim() || '既有';
        if (reg === '移除') removed++;
        if (!v.county) v.county = old[0];
        if (!v.dept) v.dept = old[1];
        rows[at[v.id]] = rowOut(v, reg);
        updated++;
      });
    }

    ensureRows_(sh, rows.length + 1);
    sh.getRange(2, 1, rows.length, PC.NAME).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, cols).setValues(rows);
    if (last > rows.length + 1) sh.getRange(rows.length + 2, 1, last - rows.length - 1, PEOPLE_HEADERS.length).clearContent();
    SpreadsheetApp.flush();
    markPeopleDirty_();
    clearLockCheck_();
    log_('匯入名單', true, Date.now() - t0, (p.mode === 'replace' ? '整份換掉' : '加入') + '：新增 ' + added + '、更新 ' + updated + (backup ? '，備份：' + backup : ''));
    return {
      ok: true, people: prepPeopleList_(),
      message: p.mode === 'replace'
        ? '名單已換成新的 ' + added + ' 人。' + (backup ? '\n原本的資料備份在雲端硬碟：' + backup : '')
        : '新增 ' + added + ' 人、更新 ' + updated + ' 人。' + (removed ? '\n其中 ' + removed + ' 人之前被移除，仍然是移除狀態，要參加請到名單按「恢復」。' : ''),
    };
  });
}

// act：save 新增或修改、remove 移除、restore 恢復；row 與 oldId 要對得上，避免改到別人
function prepPerson_(p) {
  return prepWrite_([STATE.PREP], '名單', () => {
    const sh = sheet_(SHEET.PEOPLE);
    const row = Number(p.row) || 0;
    if (row) {
      const same = row >= 2 && row <= sh.getLastRow() && normId(sh.getRange(row, PC.ID).getDisplayValue()) === normId(p.oldId);
      if (!same) return { ok: false, code: 'stale', message: '名單剛剛被別人改過，請重新整理頁面再試一次。' };
    }
    let message = '';
    if (p.act === 'remove' || p.act === 'restore') {
      if (!row) return { ok: false, message: '沒有指定人員。' };
      sh.getRange(row, PC.REG).setValue(p.act === 'remove' ? '移除' : '既有');
      message = p.act === 'remove' ? '已移除，可以隨時恢復。' : '已恢復。';
    } else if (p.act === 'save') {
      const v = prepCleanPerson_(p.person || {});
      const why = prepPersonError_(v);
      if (why) return { ok: false, message: why + '。' };
      const last = sh.getLastRow();
      const ids = last >= 2 ? sh.getRange(2, PC.ID, last - 1, 1).getDisplayValues() : [];
      if (ids.some((r, i) => i + 2 !== row && normId(r[0]) === v.id)) return { ok: false, message: '工號 ' + v.id + ' 已經在名單上。' };
      const to = row || last + 1;
      ensureRows_(sh, to);
      sh.getRange(to, 1, 1, PC.NAME).setNumberFormat('@');
      sh.getRange(to, 1, 1, PC.ELIGIBLE).setValues([[v.county, v.dept, v.unit, v.id, v.name, v.eligible]]);
      if (!row) sh.getRange(to, PC.REG).setValue('既有');
      message = (row ? '已修改 ' : '已新增 ') + v.name + '。';
    } else {
      return { ok: false, code: 'badAction', message: '未知的動作' };
    }
    SpreadsheetApp.flush();
    markPeopleDirty_();
    clearLockCheck_();
    log_('修改名單', true, null, p.act + ' ' + normId((p.person && p.person.id) || p.oldId));
    return { ok: true, message: message, people: prepPeopleList_() };
  });
}

// ── 獎項 ────────────────────────────────────────────

// 整份獎項一次寫入，順序就是排序；hash 對不上代表別人改過
function prepPrizes_(p) {
  const list = (Array.isArray(p.prizes) ? p.prizes : []).map(x => ({
    name: prepText_(x.name), desc: prepText_(x.desc, 300), qty: Number(x.qty), photo: prepText_(x.photo), mode: prepText_(x.mode),
  }));
  if (list.length > PREP_MAX_PRIZES) return { ok: false, message: '獎項最多 ' + PREP_MAX_PRIZES + ' 個。' };
  for (let i = 0; i < list.length; i++) {
    const x = list[i];
    const where = '第 ' + (i + 1) + ' 個獎項：';
    if (!x.name) return { ok: false, message: where + '名稱空白。' };
    if (!(x.qty >= 1 && x.qty <= 10 && Math.floor(x.qty) === x.qty)) return { ok: false, message: where + '數量要是 1～10 的整數。' };
    if (PRIZE_MODES.indexOf(x.mode) < 0) return { ok: false, message: where + '請選擇抽法。' };
    if (prepHasFormula_([x.name, x.desc, x.photo])) return { ok: false, message: where + '內容不能用等號開頭。' };
  }
  return prepWrite_([STATE.PREP, STATE.OPEN], '獎項', () => {
    if (String(p.hash || '') !== prizeHash_(readPrizes_())) {
      return { ok: false, code: 'stale', message: '獎項剛剛被別人改過，這次沒有儲存。請重新整理頁面，看過最新的內容再改。' };
    }
    const sh = sheet_(SHEET.PRIZES);
    if (sheet_(SHEET.WINNERS).getLastRow() > 1) {
      return { ok: false, code: 'leftover', message: '還有彩排留下的得獎紀錄，請先到「彩排」清除資料，再改獎項。' };
    }
    const last = sh.getLastRow();
    if (list.length) {
      ensureRows_(sh, list.length + 1);
      [PZ.NAME, PZ.DESC, PZ.PHOTO].forEach(c => sh.getRange(2, c, list.length, 1).setNumberFormat('@'));
      sh.getRange(2, 1, list.length, PRIZE_HEADERS.length).setValues(list.map((x, i) => [i + 1, x.name, x.desc, x.qty, x.photo, x.mode, '']));
    }
    if (last > list.length + 1) sh.getRange(list.length + 2, 1, last - list.length - 1, PRIZE_HEADERS.length).clearContent();
    // 指定的下一個獎項被改名或刪掉時，改回照排序
    const next = sheet_(SHEET.CONSOLE).getRange(CON_ROW.NEXT_PRIZE, 2);
    const nextName = String(next.getValue() || '');
    if (nextName && !list.some(x => x.name === nextName)) next.clearContent();
    SpreadsheetApp.flush();
    clearLockCheck_();
    log_('修改獎項', true, null, list.length + ' 個');
    const saved = sortedPrizes_();
    return { ok: true, message: '已儲存 ' + list.length + ' 個獎項。', prizes: saved.map(prepPrizeOut_), prizeHash: prizeHash_(saved) };
  });
}

// ── 圖片 ────────────────────────────────────────────

// role：home、prize、draw、logo 會直接寫進設定；photo 只回傳檔名，儲存獎項時才生效
function prepUpload_(p) {
  const isPhoto = p.role === 'photo';
  if (!isPhoto && !Object.prototype.hasOwnProperty.call(IMAGE_SETTINGS, p.role)) return { ok: false, message: '未知的圖片用途。' };
  if (p.mime !== 'image/jpeg' && p.mime !== 'image/png') return { ok: false, message: '只能上傳 JPG 或 PNG。' };
  if (String(p.data || '').length > PREP_MAX_IMAGE * 4 / 3 + 4) return { ok: false, message: '圖片太大。' };
  const bytes = Utilities.base64Decode(String(p.data || ''));
  if (!bytes.length) return { ok: false, message: '圖片是空的。' };
  const allowed = isPhoto ? [STATE.PREP, STATE.OPEN] : [STATE.PREP, STATE.OPEN, STATE.CLOSED];
  return prepWrite_(allowed, '圖片', () => {
    ensureFolders_();
    const label = isPhoto ? prepText_(p.label, 30).replace(/[^\p{L}\p{N}]+/gu, '') || '獎品' : IMAGE_SETTINGS[p.role].replace('圖片_', '');
    // 檔名帶時間，不會蓋掉原本的檔案
    const name = label + '-' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMddHHmmss') + Utilities.getUuid().slice(0, 4);
    const file = DriveApp.getFolderById(sysGet_('素材資料夾ID'))
      .createFile(Utilities.newBlob(bytes, p.mime, name + (p.mime === 'image/png' ? '.png' : '.jpg')));
    if (!isPhoto) {
      prepWriteSetting_(IMAGE_SETTINGS[p.role], name);
      invalidateConfig_();
    }
    SpreadsheetApp.flush();
    log_('上傳圖片', true, null, name);
    return { ok: true, message: '已上傳。', name: name, image: { id: file.getId(), key: photoKey_(name) }, settings: prepReadSettings_() };
  });
}

// 前台不再使用這張圖；雲端硬碟裡的檔案留著
function prepClearImage_(p) {
  if (!Object.prototype.hasOwnProperty.call(IMAGE_SETTINGS, p.role)) return { ok: false, message: '未知的圖片用途。' };
  return prepWrite_([STATE.PREP, STATE.OPEN, STATE.CLOSED], '圖片', () => {
    prepWriteSetting_(IMAGE_SETTINGS[p.role], '');
    SpreadsheetApp.flush();
    invalidateConfig_();
    log_('移除圖片', true, null, IMAGE_SETTINGS[p.role]);
    return { ok: true, message: '已拿掉這張圖。', settings: prepReadSettings_() };
  });
}

function prepImage_(p) {
  if (!prepImages_().some(x => x.id === String(p.id))) return { ok: false, message: '找不到這張圖。' };
  const blob = DriveApp.getFileById(String(p.id)).getBlob();
  return { ok: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

// ── 連結、彩排 ───────────────────────────────────────

function prepLinks_() {
  const id = String(sysGet_('部署ID') || '');
  if (!id) return { ok: false, code: 'notInit', message: '還沒完成初始化，請系統管理者在 Sheet 執行「活動前 › 初始化」。' };
  return Object.assign({ ok: true }, eventLinks_(id));
}

function prepRehearse_(p) {
  switch (p.act) {
    case 'start': return startCheckin_(!!p.confirm);
    case 'simulate': return simulateCheckin_();
    case 'close': return closeCheckin_();
    case 'lock': return lockPool_();
    // 從網頁清除一律先備份
    case 'clear': return clearDataConfirmed(p.text, true);
    default: return { ok: false, code: 'badAction', message: '未知的動作' };
  }
}
