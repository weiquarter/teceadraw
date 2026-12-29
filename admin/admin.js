// 後台網頁：定時讀取狀態總覽，依階段顯示說明、下一步檢查與區塊，提供流程切換、人員、獎項與前台控制；寫入都由 GAS 檢查狀態後執行。
(() => {
'use strict';

const POLL_MS = 4000;
const STALE_SEC = 15;
const REQUIRED_BUILD = 15;
const TABS_BUILD = 20;
const BACK_BUILD = 21;
const WIN_BUILD = 22;
const STATES = ['準備中', '報到中', '已截止', '已鎖定', '抽獎中', '已結束'];

// 各階段的說明：是什麼、員工看到什麼、前台看到什麼、你現在要做什麼
const STAGE_TEXT = {
  '準備中': ['活動還沒開始，正在準備資料。', '掃 QR code 會看到「系統準備中」，還不能報到。', '主頁，還不能抽獎。', '確認資料檢查沒有錯誤，報到時間到了按「開始報到」。'],
  '報到中': ['員工正在掃 QR code 報到。', '輸入工號、確認後就完成報到，畫面可以截圖。', '主頁顯示報到 QR code 與即時報到人數。', '名單上沒有的人用「現場新增」；手機不方便的人搜尋工號幫他「補報到」；報到時間到了按「截止報到」。'],
  '已截止': ['報到已經結束，正在確認最後的抽獎名單。', '已報到的人可以查到自己的報到時間；沒報到的人會看到「報到已截止」。', '主頁，還不能抽獎。', '漏報到的人可以用「補報到」補上；名單沒問題後按「鎖定名單」。'],
  '已鎖定': ['抽獎名單已經固定，等前台開始抽獎。', '已報到的人仍可查詢自己的報到狀態。', '已載入名單，按 ? 看到的名單版本要跟這裡一樣。', '請前台確認版本號一致；前台抽出第一位就會自動進入「抽獎中」。要改名單或獎項，先按「解除鎖定」。'],
  '抽獎中': ['前台正在抽獎。', '已報到的人仍可查詢自己的報到狀態。', '依主持人口令抽獎、作廢、補抽。', '貴賓還沒到時，改「下一個要抽的獎項」；留意前台監看是否斷線；全部抽完後按「結束活動」。'],
  '已結束': ['活動已經結束。', '看到「活動已結束」。', '顯示「活動已結束」，不能再抽獎。', '到下面的「得獎名單」下載或列印；要註記領獎狀況，按名字旁邊的「備註」。'],
};
const MORE_LABELS = ['這個階段是什麼', '員工那邊看到什麼', '前台那邊看到什麼'];

// 各階段展開並排在前面的區塊；其他區塊收合
const SECTION_ORDER = ['people', 'stats', 'next', 'prizes', 'winners', 'stage', 'snap', 'checks'];
const OPEN_BY_STATE = {
  '準備中': ['checks', 'prizes'],
  '報到中': ['people', 'stats'],
  '已截止': ['people', 'prizes'],
  '已鎖定': ['stage', 'snap'],
  '抽獎中': ['stage', 'next'],
  '已結束': ['winners'],
};
const LOCKED_NOTE = { people: '要改請先解除鎖定', prizes: '要改請先解除鎖定' };

const params = new URLSearchParams(location.search);
const deployId = params.get('e') || '';
const key = params.get('k') || '';
const API = 'https://script.google.com/macros/s/' + encodeURIComponent(deployId) + '/exec';
const WHO_KEY = 'td-admin:who';

const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

let S = null;            // 最近一次狀態總覽
let statusAt = 0;        // 收到狀態時的本機時間
let lastQuery = '';
let searchSeq = 0;
let pollTimer = null;
let blocked = false;
let preview = '';        // 預覽中的階段，空白＝看目前階段
let layoutState = '';
let stepsState = '';    // 區塊展開狀態對應的階段
let wins = null;          // 得獎名單，null 是還沒讀取
let winSig = '';         // 讀取時的已抽數量，變了就重讀
let audit = null;         // 得獎名單跟抽獎紀錄不一致的地方，空陣列是一致
let winSeq = 0;
let winBusy = false;
let refreshSeq = 0;
let userOpen = {};       // 操作員在這個階段手動展開或收合的區塊
let layoutOpen = {};     // 程式最後一次設定的展開狀態，用來分辨是不是操作員自己點的

// ── 呼叫 GAS ─────────────────────────────────────────

function normId(s) {
  return String(s || '')
    .replace(/[！-～]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[\s　]/g, '')
    .toUpperCase();
}

async function call(op, data, timeoutMs) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs || 45000);
  try {
    const body = Object.assign({ a: 'admin', op, k: key, who: localStorage.getItem(WHO_KEY) || '' }, data || {});
    const res = await fetch(API, {
      method: 'POST', body: JSON.stringify(body),
      headers: { 'Content-Type': 'text/plain;charset=utf-8' }, signal: ctrl.signal,
    });
    const r = await res.json();
    if (r && r.code === 'badKey') { block('後台連結已失效。\n請向系統管理者索取新的後台連結（Sheet「摸彩系統 › 活動前 › 產生連結」）。'); throw new Error('badKey'); }
    if (r && r.code === 'badAction' && op === 'status') { block('後台程式版本太舊，還沒有後台網頁的功能。\n請系統管理者到 Apps Script「管理部署作業」編輯現有部署、版本選最新。'); throw new Error('old'); }
    return r;
  } finally {
    clearTimeout(timer);
  }
}

// 寫入動作：按鈕顯示處理中，完成後立刻重新讀狀態
async function act(btn, op, data, timeoutMs) {
  if (btn) { btn.disabled = true; btn.classList.add('busy'); }
  try {
    return await call(op, data, timeoutMs);
  } catch (err) {
    if (err.message !== 'badKey' && err.message !== 'old') {
      toast('連不到後台，不確定這次有沒有執行。請看畫面上的最新狀態再決定要不要重按。', true);
    }
    return null;
  } finally {
    if (btn) { btn.classList.remove('busy'); btn.disabled = false; }
    refresh();
  }
}

function block(text) {
  blocked = true;
  clearTimeout(pollTimer);
  $('app').hidden = true;
  $('buildWarn').hidden = true;
  $('block').hidden = false;
  $('block').textContent = text;
}

// ── 提示與對話框 ─────────────────────────────────────

function toast(text, bad) {
  const el = document.createElement('div');
  el.className = 'toast' + (bad ? ' bad' : '');
  el.textContent = text;
  $('toasts').appendChild(el);
  setTimeout(() => el.remove(), bad ? 7000 : 4000);
}

// 顯示結果：短訊息用提示，長訊息或失敗用對話框
function showResult(r) {
  if (!r) return;
  const text = r.message || '';
  if (r.ok && text.length < 60 && text.indexOf('\n') < 0) return toast(text || '完成');
  return dialog({ title: r.title || (r.ok ? '完成' : '沒有執行'), text, buttons: [{ label: '知道了', value: true, primary: true }] });
}

// buttons: [{ label, value, primary, danger }]；validate 回傳錯誤字串
function dialog({ title, text, html, buttons, validate, focus }) {
  return new Promise(resolve => {
    const d = $('dlg');
    $('dlgTitle').textContent = title || '';
    if (html != null) $('dlgBody').innerHTML = html; else $('dlgBody').textContent = text || '';
    $('dlgErr').hidden = true;
    const btns = $('dlgBtns');
    btns.innerHTML = '';
    (buttons || [{ label: '知道了', value: true, primary: true }]).forEach(b => {
      const el = document.createElement('button');
      el.type = 'button';
      el.className = 'btn' + (b.primary ? ' primary' : '') + (b.danger ? ' danger' : '');
      el.textContent = b.label;
      el.onclick = () => {
        if (b.value && validate) {
          const msg = validate();
          if (msg) { $('dlgErr').textContent = msg; $('dlgErr').hidden = false; return; }
        }
        d.close();
        resolve(b.value);
      };
      btns.appendChild(el);
    });
    d.onclose = () => resolve(null);
    d.showModal();
    const f = focus && $(focus);
    if (f) f.focus();
    // Enter 送出主要按鈕
    $('dlgForm').onsubmit = e => { e.preventDefault(); const p = btns.querySelector('.primary, .danger'); if (p) p.click(); };
  });
}

const confirmBox = (title, text, okLabel, danger) =>
  dialog({ title, text, buttons: [{ label: '取消', value: false }, { label: okLabel || '確定', value: true, primary: !danger, danger: !!danger }] });

// ── 操作者 ──────────────────────────────────────────

async function askName(required) {
  const cur = localStorage.getItem(WHO_KEY) || '';
  const v = await dialog({
    title: '請輸入你的名字',
    html: '<p>每個操作都會記在 Log 分頁，方便事後查是誰按的。名字只存在這台電腦。</p>' +
      '<label class="field"><span>名字</span><input type="text" id="fWho" maxlength="20" value="' + esc(cur) + '"></label>',
    buttons: required ? [{ label: '開始使用', value: true, primary: true }] : [{ label: '取消', value: false }, { label: '儲存', value: true, primary: true }],
    validate: () => ($('fWho').value.trim() ? '' : '請輸入名字'),
    focus: 'fWho',
  });
  if (v) localStorage.setItem(WHO_KEY, $('fWho') ? $('fWho').value.trim() : cur);
  if (required && !localStorage.getItem(WHO_KEY)) return askName(true);
  $('who').textContent = '操作者：' + (localStorage.getItem(WHO_KEY) || '—');
}

// ── 狀態總覽 ────────────────────────────────────────

async function refresh() {
  if (blocked) return;
  clearTimeout(pollTimer);
  // 只用最後一次送出的結果，避免較慢的舊回應蓋掉新狀態
  const seq = ++refreshSeq;
  try {
    const r = await call('status', null, 30000);
    if (seq !== refreshSeq) return;
    if (r && r.ok) {
      S = r;
      statusAt = Date.now();
      setConn(true);
      render();
    } else if (r) {
      setConn(false, r.message || '讀取狀態失敗');
    }
  } catch (err) {
    if (blocked || seq !== refreshSeq) return;
    setConn(false, '連不到後台');
  }
  if (!blocked) pollTimer = setTimeout(refresh, document.hidden ? POLL_MS * 4 : POLL_MS);
}

function setConn(ok, text) {
  const c = $('conn');
  c.classList.toggle('bad', !ok);
  c.querySelector('span').textContent = ok
    ? '已更新 ' + new Date().toLocaleTimeString('zh-TW', { hour12: false })
    : text + '，自動重試中';
}

// 名單能不能改；可以改回傳空字串（跟 GAS 的 personBlock_ 相同）
function personBlock(needsCheckin) {
  const st = S.state;
  if (st === '準備中' && needsCheckin) return '還沒開始報到，要先按「開始報到」。';
  if (st === '已鎖定') return '已鎖定名單，要先「解除鎖定」才能改。';
  if (st === '抽獎中') return '已開始抽獎，名單不能再改。';
  if (st === '已結束') return '活動已結束。';
  return '';
}

function render() {
  $('app').hidden = false;
  $('title').textContent = S.title || '（未設定活動名稱）';
  document.title = (S.title ? S.title + '｜' : '') + '摸彩系統 後台';
  if (S.sheetUrl) { $('sheetLink').href = S.sheetUrl; $('sheetLink').hidden = false; }
  renderTabs(S.build);
  renderBuild();
  renderFlow();
  renderAlerts();
  renderSections();
  renderStats();
  renderPrizes();
  renderStage();
  renderChecks();
  renderWinners();
  const pb = personBlock(false);
  $('peopleNote').hidden = !pb;
  $('peopleNote').textContent = pb;
  $('addPerson').disabled = !!pb;
  $('addPerson').title = pb;
  if (lastResults && lastResults.q === lastQuery) renderResults(lastResults);
}

// 兩個頁面共用同一把金鑰；部署版本夠新才顯示分頁
function renderTabs(build) {
  $('tabs').hidden = !(build >= TABS_BUILD);
  $('tabPrep').href = '../prep/' + location.search;
  $('tabAdmin').href = '../admin/' + location.search;
}

// 部署版本比網頁需要的舊：顯示提醒，新欄位不顯示，舊功能照常
function renderBuild() {
  const build = Number(S.build) || 0;
  const old = build < REQUIRED_BUILD;
  $('buildWarn').hidden = !old;
  if (old) {
    $('buildWarn').textContent = '部署版本太舊（目前 BUILD ' + (build || '不明') + '，需要 ' + REQUIRED_BUILD +
      '），新功能還不能用，請系統管理者到 Apps Script 編輯現有部署、版本選最新。';
  }
}

// ── 流程卡片 ─────────────────────────────────────────

function renderFlow() {
  if (preview === S.state) preview = '';
  const shown = preview || S.state;
  const i = STATES.indexOf(S.state);
  $('steps').innerHTML = STATES.map((s, j) =>
    '<li><button type="button" data-step="' + esc(s) + '" class="' + (j < i ? 'done' : j === i ? 'cur' : '') + (s === preview ? ' pv' : '') + '"' +
    (j === i ? ' aria-current="step"' : '') + '>' + esc(s) + '</button></li>').join('');

  // 手機上步驟列可橫向捲動，換階段時把目前階段捲進畫面
  if (S.state !== stepsState) {
    stepsState = S.state;
    const cur = $('steps').querySelector('button.cur');
    if (cur) cur.scrollIntoView({ block: 'nearest', inline: 'center' });
  }
  $('previewBar').hidden = !preview;
  $('previewText').textContent = preview ? '預覽：' + preview + '（目前是' + S.state + '）' : '';
  $('nowLine').innerHTML = (preview ? '預覽：' : '目前：') + '<b>' + esc(shown) + '</b>';

  const t = STAGE_TEXT[shown] || ['', '', '', ''];
  $('todo').textContent = t[3];
  $('moreList').innerHTML = MORE_LABELS.map((label, k) => '<dt>' + esc(label) + '</dt><dd>' + esc(t[k]) + '</dd>').join('');

  $('flowSide').hidden = !!preview;
  if (!preview) {
    renderFlowButtons();
    renderGuide();
  }
}

function renderFlowButtons() {
  const b = [];
  const add = (label, handler, cls) => b.push({ label, handler, cls });
  const ready = !S.guide || S.guide.ready;
  if (S.state === '準備中') add('開始報到', flowStart, 'primary big');
  if (S.state === '報到中') add('截止報到', el => flowSimple(el, 'close', '截止後，還沒報到的人就不能自己報到（之後仍可由後台補報到，直到鎖定名單）。'), 'primary big');
  if (S.state === '報到中' && S.build >= BACK_BUILD) add('退回準備中', el => flowSimple(el, 'back', '太早開始報到時使用。員工會暫時不能報到，掃 QR code 會看到「系統準備中」。已經報到的紀錄會保留。'), '');
  if (S.state === '已截止') add('鎖定名單', el => flowSimple(el, 'lock'), 'primary big');
  if (S.state === '已截止') add('重新開放報到', el => flowSimple(el, 'reopen', '回到「報到中」，員工可以繼續掃 QR code 報到。不小心按到截止時使用；報到時間到了要再按一次「截止報到」。'), '');
  if (S.state === '已鎖定') add('解除鎖定', el => flowSimple(el, 'unlock', '解除後回到「已截止」，可以修改人員與獎項，改完要再按「鎖定名單」，前台也要重新整理。'), '');
  if (S.state === '抽獎中') add('結束活動', flowEnd, 'danger big');
  const box = $('flowBtns');
  box.innerHTML = '';
  b.forEach(x => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = 'btn ' + x.cls;
    el.textContent = x.label;
    // 下一步檢查擋下時，主要按鈕不能按（解除鎖定不受影響）
    if (x.cls.indexOf('big') >= 0 && !ready) { el.disabled = true; el.title = '先處理右邊列出的問題'; }
    el.onclick = () => x.handler(el);
    box.appendChild(el);
  });
}

// 下一步檢查：能按顯示綠色「可以按」，不能按或要注意的列出「原因 → 處理方式」
function renderGuide() {
  const g = S.guide;
  const box = $('guide');
  // 已結束時下方已有一整塊說明，這裡不重複
  if (!g || S.state === '已結束') { box.innerHTML = ''; return; }
  const line = (cls, x) => '<li class="' + cls + '"><b>' + esc(x.reason) + '</b>' + (x.fix ? '<span class="fix">→ ' + esc(x.fix) + '</span>' : '') + '</li>';
  const parts = [];
  if (g.action && g.ready) parts.push('<div class="ok">可以按「' + esc(g.action) + '」</div>');
  if (g.action && !g.ready) parts.push('<div class="stop">還不能按「' + esc(g.action) + '」</div>');
  if (g.wait && g.wait.length) parts.push('<div class="waiting">等待中</div>');
  const items = (g.items || []).map(x => line(x.level === 'block' ? 'stopper' : 'warn', x))
    .concat((g.wait || []).map(x => line('wait', x)));
  if (items.length) parts.push('<ul>' + items.join('') + '</ul>');
  if (g.note) parts.push('<p class="gnote">' + esc(g.note) + '</p>');
  box.innerHTML = parts.join('');
}

function renderAlerts() {
  const a = [];
  if (!S.deployed && !(S.guide && S.state === '準備中')) a.push('還沒完成初始化（部署 ID 未設定），請系統管理者執行「活動前 › 初始化」。');
  if (S.snapshot.prizeChanged && S.state !== '已鎖定') a.push('獎項在鎖定後被修改，前台會拒絕抽獎。還沒開抽：解除鎖定 → 重新鎖定。已經開抽：把獎項分頁改回原樣。');
  if (S.stage.rejected > 0) a.push('有 ' + S.stage.rejected + ' 筆抽獎結果沒有收下：可能是換電腦後舊的那台補傳，或結果不合抽獎規則。請拿台下看到的結果跟得獎名單核對。');
  if (S.errors10 > 0) a.push('最近 10 分鐘有 ' + S.errors10 + ' 次系統錯誤，請通知系統管理者看 Log 分頁。');
  $('alerts').innerHTML = a.map(t => '<div class="alert">' + esc(t) + '</div>').join('');
}

// ── 依階段排列的區塊 ─────────────────────────────────

function renderSections() {
  const st = S.state;
  if (st !== layoutState) { layoutState = st; userOpen = {}; }
  const openList = OPEN_BY_STATE[st] || [];
  const ended = st === '已結束';
  $('endNote').hidden = !ended;
  $('endNote').style.order = 0;

  // 抽獎中把「下一個要抽的獎項」從獎項區塊拉出來，其他階段放回獎項區塊
  const drawing = st === '抽獎中';
  $('sec-next').hidden = !drawing;
  const home = drawing ? $('nextHome') : $('sec-prizes').querySelector('.sec-body');
  if ($('nextBox').parentNode !== home) {
    if (drawing) home.appendChild($('nextBox'));
    else home.insertBefore($('nextBox'), $('prizeNote'));
  }

  let order = 1;
  const placed = {};
  openList.forEach(id => { placed[id] = order++; });
  SECTION_ORDER.forEach(id => { if (!placed[id]) placed[id] = 100 + order++; });
  SECTION_ORDER.forEach(id => {
    const el = $('sec-' + id);
    const byDefault = openList.indexOf(id) >= 0;
    const open = id in userOpen ? userOpen[id] : byDefault;
    layoutOpen[id] = open;
    if (el.open !== open) el.open = open;
    el.style.order = placed[id];
    el.classList.toggle('sec-main', byDefault);
    el.querySelector('.sum-note').textContent = st === '已鎖定' && LOCKED_NOTE[id] ? LOCKED_NOTE[id] : summaryNote(id);
  });
}

// 收合時標題旁的一行摘要
function summaryNote(id) {
  if (id === 'stats') return S.stats.checked + ' / ' + S.stats.total + ' 已報到';
  if (id === 'snap') return S.snapshot.locked ? '版本 ' + S.snapshot.version + '・' + S.snapshot.pool + ' 人' : '還沒鎖定';
  if (id === 'stage') return S.stage.active ? '前台 ' + S.stage.active + (S.stage.page ? '・' + S.stage.page : '') : '還沒有前台開啟';
  if (id === 'checks') return S.checks.rows.length ? S.checks.rows.filter(r => r[0] === '錯誤').length + ' 個錯誤' : '';
  if (id === 'prizes') return S.prizes.length + ' 項';
  if (id === 'winners') { const n = S.prizes.reduce((a, p) => a + (p.drawn || 0), 0); return n ? n + ' 位' : '還沒有得獎人'; }
  if (id === 'next') return S.nextPrize || (S.defaultNext ? '照排序：' + S.defaultNext : '');
  return '';
}

function renderStats() {
  $('sChecked').textContent = S.stats.checked;
  $('sTotal').textContent = S.stats.total;
  $('sEligible').textContent = S.stats.eligible;
  const s = S.snapshot;
  $('snap').innerHTML = s.locked
    ? '<div><span>名單版本</span><b>' + esc(s.version) + '</b></div><div><span>抽獎池</span><b>' + esc(s.pool) + ' 人</b></div><div><span>檢查碼</span><b class="hash">' + esc(s.hash) + '</b></div>'
    : '<p class="muted">名單還沒鎖定。</p>';
}

function renderPrizes() {
  const sel = $('nextPrize');
  if (document.activeElement !== sel) {
    const undone = S.prizes.filter(p => p.name && p.status !== '已完成');
    const count = {};
    S.prizes.forEach(p => { count[p.name] = (count[p.name] || 0) + 1; });
    // 同名獎項標排序與份數；選了寫進 Sheet 的仍是名稱
    const label = p => (count[p.name] > 1 ? p.sort + ' / ' + p.name + '（' + p.qty + ' 份）' : p.name);
    const chosen = undone.filter(p => p.name === S.nextPrize)[0];
    sel.innerHTML = '<option value="">照排序' + (S.defaultNext ? '（目前是：' + esc(S.defaultNext) + '）' : '') + '</option>' +
      undone.map(p => '<option value="' + esc(p.sort) + '" data-name="' + esc(p.name) + '">' + esc(label(p)) + '</option>').join('') +
      (S.nextPrize && !chosen ? '<option value="__done" data-name="' + esc(S.nextPrize) + '">' + esc(S.nextPrize) + '（已抽完）</option>' : '');
    sel.value = chosen ? String(chosen.sort) : S.nextPrize ? '__done' : '';
    sel.disabled = S.state === '已結束';
  }

  const next = S.nextPrize || S.defaultNext;
  $('prizeRows').innerHTML = S.prizes.map(p => {
    const status = p.status || (S.snapshot.locked ? '未抽' : '—');
    const drawn = p.drawn != null && p.drawn > 0 && p.status !== '已完成' ? '（已抽 ' + p.drawn + '）' : '';
    const qty = esc(p.qty);
    return '<tr class="' + (p.status === '已完成' ? 'done' : '') + (p.name === next && p.status !== '已完成' ? ' isnext' : '') + '">' +
      '<td class="n">' + esc(p.sort) + '</td><td class="pname">' + esc(p.name) + (p.desc ? '<div class="muted small">' + esc(p.desc) + '</div>' : '') + '</td>' +
      '<td class="n">' + qty + '</td><td class="nowrap">' + esc(p.mode) + '</td><td class="nowrap">' + esc(status) + esc(drawn) + '</td></tr>';
  }).join('') || '<tr><td colspan="5" class="muted">獎項分頁還沒有獎項</td></tr>';
}

// ── 得獎名單 ─────────────────────────────────────────

// 展開時才讀取；筆數或有效人數改變就重讀（作廢後補抽，有效人數會一樣）
function renderWinners() {
  $('sec-winners').hidden = !(S.build >= WIN_BUILD);
  if ($('sec-winners').hidden || !$('sec-winners').open) return;
  $('winNote').hidden = !(S.stage.pending > 0);
  $('winNote').textContent = '前台還有 ' + S.stage.pending + ' 筆結果沒傳上來，名單可能不完整。';
  const sig = S.state + S.winnerRows + '|' + S.prizes.map(p => p.drawn || 0).join(',');
  if (sig !== winSig && !winBusy) loadWinners(sig);
}

// 讀到最新名單回傳 true
async function loadWinners(sig) {
  const seq = ++winSeq;
  winBusy = true;
  $('winReload').disabled = true;
  try {
    const r = await call('winners');
    if (seq !== winSeq) return false;
    if (!r.ok) { toast(r.message, true); return false; }
    wins = r.winners;
    audit = r.audit || null;
    if (sig != null) winSig = sig;
    drawWinners();
    return true;
  } catch (err) {
    if (err.message !== 'badKey') toast('得獎名單讀取失敗，請再試一次。', true);
    return false;
  } finally {
    if (seq === winSeq) { winBusy = false; $('winReload').disabled = false; }
  }
}

// 下載、列印前先讀最新的名單，讀不到就不輸出
async function withFreshWinners(btn, fn) {
  btn.disabled = true;
  btn.classList.add('busy');
  const ok = await loadWinners();
  btn.classList.remove('busy');
  btn.disabled = false;
  if (wins) drawWinners();
  if (ok) fn();
}

// 依獎項分組，同名獎項依排序分開
function winGroups(list) {
  const out = [];
  list.forEach(w => {
    const k = w.sort + '|' + w.prize;
    if (!out.length || out[out.length - 1].k !== k) out.push({ k, prize: w.prize, desc: w.desc, rows: [] });
    out[out.length - 1].rows.push(w);
  });
  return out;
}

function drawWinners() {
  const list = wins.filter(w => !w.voided || $('winVoid').checked);
  const valid = wins.filter(w => !w.voided).length;
  $('winAudit').hidden = !audit || (!wins.length && !audit.length);
  $('winAudit').className = 'win-audit' + (audit && audit.length ? ' bad' : '');
  $('winAudit').innerHTML = !audit ? '' : !audit.length ? '✓ 已核對：名單跟抽獎紀錄完全一致，沒有人重複得獎。'
    : '<b>名單跟抽獎紀錄有 ' + audit.length + ' 處不一致，請先核對再發獎</b><ul>' + audit.map(x => '<li>' + esc(x) + '</li>').join('') + '</ul>';
  $('winCsv').disabled = !wins.length;
  $('winPrint').disabled = !valid;
  $('winList').innerHTML = !list.length ? '<p class="muted">還沒有得獎人。</p>' : '<p class="muted small">共 ' + valid + ' 位得獎人</p>' + winGroups(list).map(g =>
    '<h3 class="win-h">' + esc(g.prize) + (g.desc ? '<small>' + esc(g.desc) + '</small>' : '') + '</h3>' +
    g.rows.map(w => '<div class="win' + (w.voided ? ' voided' : '') + '"><b class="win-n">' + esc(w.seq) + '</b><div class="win-who"><b>' + esc(w.name) + '</b> <span>' + esc(w.unit) + '</span> <span class="win-id">' + esc(w.id) + '</span>' +
      (w.voided ? ' <span class="badge out">作廢</span>' : '') + (w.note ? '<div class="win-note">' + esc(w.note) + '</div>' : '') + '</div>' +
      '<button type="button" class="btn sm" data-win="' + w.row + '">備註</button></div>').join('')).join('');
}

async function editWinNote(btn) {
  const w = wins.find(x => x.row === Number(btn.dataset.win));
  const ok = await dialog({
    title: w.name + '・' + w.prize,
    html: '<label class="field"><span>備註</span><input type="text" id="fNote" maxlength="100" placeholder="例如：已領獎、同事代領" value="' + esc(w.note) + '"></label>',
    buttons: [{ label: '取消', value: false }, { label: '儲存', value: true, primary: true }],
    focus: 'fNote',
  });
  if (!ok) return;
  const r = await act(btn, 'winnerNote', { row: w.row, id: w.id, prize: w.prize, seq: w.seq, note: $('fNote').value });
  if (!r) return;
  showResult(r);
  loadWinners();
}

const today = () => { const d = new Date(); return '' + d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0'); };

// Excel 直接打開 CSV 時，工號開頭的 0 要寫成 ="0012" 才會留著；其他內容用等號之類開頭的加上單引號，避免變成公式
function winCsv() {
  const q = v => '"' + String(v).replace(/"/g, '""') + '"';
  const text = v => q(/^[=+\-@\t]/.test(v) ? "'" + v : v);
  const id = v => (/^[\w-]+$/.test(v) ? q('="' + v + '"') : text(v));
  const lines = [['獎項排序', '獎項', '獎品說明', '序號', '單位', '工號', '姓名', '狀態', '備註', '抽出時間'].map(q).join(',')]
    .concat(wins.map(w => [text(w.sort), text(w.prize), text(w.desc), text(w.seq), text(w.unit), id(w.id), text(w.name), q(w.voided ? '作廢' : '有效'), text(w.note), text(w.time)].join(',')));
  return '\uFEFF' + lines.join('\r\n');
}

function downloadWinners() {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([winCsv()], { type: 'text/csv;charset=utf-8' }));
  a.download = '得獎名單_' + (S.title || '活動').replace(/[\\/:*?"<>|]/g, '') + '_' + today() + '.csv';
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

// 作廢的不印
function printWinners() {
  const list = wins.filter(w => !w.voided);
  $('winSheet').innerHTML = '<h1>' + esc(S.title) + ' 得獎名單</h1><p>共 ' + list.length + ' 位</p>' + winGroups(list).map(g =>
    '<table><caption>' + esc(g.prize) + (g.desc ? '　<small>' + esc(g.desc) + '</small>' : '') + '</caption><thead><tr><th>序號</th><th>單位</th><th>工號</th><th>姓名</th><th>備註／簽收</th></tr></thead><tbody>' +
    g.rows.map(w => '<tr><td>' + esc(w.seq) + '</td><td>' + esc(w.unit) + '</td><td>' + esc(w.id) + '</td><td>' + esc(w.name) + '</td><td>' + esc(w.note) + '</td></tr>').join('') + '</tbody></table>').join('');
  window.print();
}

function renderStage() {
  const st = S.stage;
  const lagSec = st.reported ? Math.round((S.now - st.reported + (Date.now() - statusAt)) / 1000) : null;
  const stale = lagSec == null || lagSec > STALE_SEC;
  const ago = lagSec == null ? '還沒有回報' : lagSec < 60 ? lagSec + ' 秒前' : lagSec < 3600 ? Math.floor(lagSec / 60) + ' 分鐘前' : '超過 1 小時';
  const rows = [
    ['作用中前台代號', st.active || '（還沒有前台開啟）', ''],
    ['目前頁面', st.page || '—', ''],
    ['目前獎項', st.prize || '—', ''],
    ['待同步筆數', st.pending, st.pending > 0 ? 'bad' : ''],
    ['最後回報', ago + (stale && st.active ? '（前台可能斷線，可以繼續抽，連回來會自動補上）' : ''), stale && st.active ? 'bad' : ''],
    ['沒有收下的結果', st.rejected ? st.rejected + ' 筆' : '—', st.rejected ? 'bad' : ''],
  ];
  $('stageInfo').innerHTML = rows.map(r => '<dt>' + esc(r[0]) + '</dt><dd class="' + r[2] + '">' + esc(r[1]) + '</dd>').join('');
  $('forceHome').disabled = S.state === '已結束';
  $('forceSwitch').disabled = S.state === '已結束';
}

function renderChecks() {
  $('checkTitle').textContent = S.checks.title || '還沒有檢查過';
  const open = [...$('issues').querySelectorAll('li.open b')].map(b => b.textContent);
  $('issues').innerHTML = S.checks.rows.map(r =>
    '<li class="' + (r[0] === '錯誤' ? 'err' : '') + (open.indexOf(r[1]) >= 0 ? ' open' : '') + '" title="點一下展開或收合"><span class="lv">' + esc(r[0]) + '</span><b>' + esc(r[1]) + '</b>' +
    (r[2] ? '<span class="detail">' + esc(r[2]) + '</span>' : '') + '</li>').join('');
}

// ── 流程 ────────────────────────────────────────────

// 遇到彩排留下的資料：只能「保留並開始」或取消，清除資料要到「活動準備」
async function flowStart(btn) {
  let r = await act(btn, 'flow', { act: 'start' });
  if (r && r.code === 'leftover') {
    const v = await dialog({
      title: r.title, text: r.message,
      buttons: [{ label: '取消', value: null }, { label: '保留並開始', value: 'keep', primary: true }],
    });
    if (v !== 'keep') return;
    r = await act(btn, 'flow', { act: 'start', confirm: true });
  }
  showResult(r);
}

// warn 有內容時先確認；按鈕文字就是動作名稱
async function flowSimple(btn, op, warn) {
  const title = btn.textContent;
  if (warn && !(await confirmBox('確定要「' + title + '」？', warn, title))) return;
  showResult(await act(btn, 'flow', { act: op }, 90000));
}

async function flowEnd(btn) {
  const undone = (S.guide && S.guide.undone) || [];
  const pending = S.stage.pending ? '\n\n⚠️ 前台還有 ' + S.stage.pending + ' 筆結果沒傳上來，現在結束的話，這些結果不會進得獎名單。' : '';
  const left = pending + (undone.length
    ? '\n\n還有 ' + undone.length + ' 個獎項沒抽完：\n・' + undone.join('\n・')
    : '\n\n所有獎項都已抽完。');
  const ok = await confirmBox('確定要結束活動？', '結束後：報到頁顯示「活動已結束」、前台專屬連結失效，這個動作不能復原。' + left, '結束活動', true);
  if (!ok) return;
  showResult(await act(btn, 'flow', { act: 'end' }));
}

// ── 人員 ────────────────────────────────────────────

let lastResults = null;

async function search(q, enter) {
  q = q.trim();
  lastQuery = q;
  if (!q) { lastResults = null; $('results').innerHTML = '<p class="empty">搜尋後在這裡顯示，可以補報到、取消報到、移除或恢復。</p>'; return; }
  const seq = ++searchSeq;
  $('results').innerHTML = '<p class="empty">搜尋中…</p>';
  let r;
  try { r = await call('search', { q }); } catch (err) { if (seq === searchSeq) $('results').innerHTML = '<p class="empty">連不到後台，請再試一次。</p>'; return; }
  if (seq !== searchSeq) return;
  if (!r.ok) { $('results').innerHTML = '<p class="empty">' + esc(r.message) + '</p>'; return; }
  r.q = q;
  lastResults = r;
  renderResults(r);
  // Enter 且工號完全相符：直接補報到
  if (enter && r.exact && normId(q) === r.people[0].id) {
    const p = r.people[0];
    if (!p.time && p.reg !== '移除' && !personBlock(true)) {
      await personAct(null, 'checkin', p.id);
      $('q').select();
    } else if (p.time) {
      toast(p.unit + ' ' + p.name + ' 已於 ' + p.time + ' 報到');
      $('q').select();
    }
  }
}

function renderResults(r) {
  if (!r) return;
  if (!r.people.length) { $('results').innerHTML = '<p class="empty">找不到「' + esc(lastQuery) + '」。名單上沒有的人請按「＋ 現場新增」。</p>'; return; }
  const timeBlock = personBlock(true);
  const regBlock = personBlock(false);
  const btn = (label, a, id, why, cls) =>
    '<button type="button" class="btn sm ' + (cls || '') + '" data-act="' + a + '" data-id="' + esc(id) + '"' + (why ? ' disabled title="' + esc(why) + '"' : '') + '>' + label + '</button>';
  const head = r.total > r.people.length ? '<p class="count">共 ' + r.total + ' 筆，只顯示前 ' + r.people.length + ' 筆，請輸入更完整的關鍵字。</p>' : '<p class="count">共 ' + r.total + ' 筆</p>';
  $('results').innerHTML = head + r.people.map(p => {
    const removed = p.reg === '移除';
    const badges = [
      removed ? '<span class="badge out">已移除</span>' : p.time ? '<span class="badge in">已報到 ' + esc(p.time) + '</span>' : '<span class="badge">未報到</span>',
      p.eligible === '是' ? '<span class="badge">有抽獎資格</span>' : '<span class="badge no">無抽獎資格</span>',
      p.reg === '現場新增' ? '<span class="badge">現場新增</span>' : '',
      p.prize ? '<span class="badge win">中獎：' + esc(p.prize) + '</span>' : '',
    ].join('');
    const acts = removed
      ? btn('恢復', 'restore', p.id, regBlock)
      : (p.time ? btn('取消報到', 'uncheckin', p.id, timeBlock) : btn('補報到', 'checkin', p.id, timeBlock, 'primary')) + btn('移除', 'remove', p.id, regBlock, 'danger');
    return '<div class="person' + (removed ? ' removed' : '') + '" data-pid="' + esc(p.id) + '"><div class="who">' +
      '<span class="nm">' + esc(p.name) + '</span><span class="unit">' + esc(p.unit) + '</span><span class="id">' + esc(p.id) + '</span>' +
      '<div class="meta">' + badges + '</div></div><div class="acts">' + acts + '</div></div>';
  }).join('');
}

async function personAct(btn, a, id) {
  if (a === 'remove' || a === 'uncheckin') {
    const p = lastResults && lastResults.people.find(x => x.id === id);
    const who = p ? p.unit + ' ' + p.name + '（' + id + '）' : id;
    const text = a === 'remove'
      ? who + '\n移除後報到頁會顯示查無此工號，也不會進抽獎池。之後可以按「恢復」。'
      : who + '\n清掉這個人的報到時間（例如幫錯人報到時）。';
    if (!(await confirmBox(a === 'remove' ? '確定要移除？' : '確定要取消報到？', text, a === 'remove' ? '移除' : '取消報到', a === 'remove'))) return;
  }
  const r = await act(btn, 'person', { act: a, id });
  if (!r) return;
  if (r.ok) toast(r.message); else showResult(r);
  if (r.person && lastResults) {
    const i = lastResults.people.findIndex(x => x.id === r.person.id);
    if (i >= 0) lastResults.people[i] = r.person;
    renderResults(lastResults);
    const el = document.querySelector('.person[data-pid="' + CSS.escape(r.person.id) + '"]');
    if (el) el.classList.add('flash');
  }
}

async function addPerson() {
  const canCheckin = !personBlock(true);
  const lateNote = S.state === '已截止' ? '<p class="note">已經截止報到：不勾「同時完成報到」的話，這個人不會進抽獎池。</p>' : '';
  const v = await dialog({
    title: '現場新增人員',
    html: '<p class="muted">名單上沒有的人到場時使用，會加在人員分頁最下面，登錄狀態是「現場新增」。</p>' +
      '<div class="two"><label class="field"><span>單位 *</span><input type="text" id="fUnit"></label>' +
      '<label class="field"><span>工號 *</span><input type="text" id="fId" autocapitalize="characters"></label></div>' +
      '<label class="field"><span>姓名 *</span><input type="text" id="fName"></label>' +
      '<div class="field"><span>可否摸彩 *</span><div class="radios">' +
      '<label><input type="radio" name="fElig" value="是" checked> 是</label><label><input type="radio" name="fElig" value="否"> 否</label></div></div>' +
      '<div class="two"><label class="field"><span>縣市（選填）</span><input type="text" id="fCounty"></label>' +
      '<label class="field"><span>部門（選填）</span><input type="text" id="fDept"></label></div>' +
      (canCheckin ? '<label class="check"><input type="checkbox" id="fCheckin" checked><span>同時完成報到（不勾的話，請他自己掃 QR code）</span></label>' + lateNote : ''),
    buttons: [{ label: '取消', value: false }, { label: '新增', value: true, primary: true }],
    validate: () => (!$('fUnit').value.trim() || !normId($('fId').value) || !$('fName').value.trim() ? '單位、工號、姓名都要填' : ''),
    focus: 'fUnit',
  });
  if (!v) return;
  const data = {
    unit: $('fUnit').value, id: $('fId').value, name: $('fName').value,
    eligible: document.querySelector('input[name=fElig]:checked').value,
    county: $('fCounty').value, dept: $('fDept').value,
    checkin: canCheckin && $('fCheckin').checked,
  };
  const r = await act($('addPerson'), 'addPerson', data);
  if (!r) return;
  if (r.ok) {
    toast(r.message);
    $('q').value = r.person.id;
    search(r.person.id, false);
  } else {
    showResult(r);
  }
}

// ── 前台 ────────────────────────────────────────────

async function forceSwitch(btn) {
  const v = await dialog({
    title: '強制切換前台',
    html: '<p>備用電腦打開前台專屬連結後，畫面會顯示 4 位數接手代號，輸入那個代號。</p>' +
      '<label class="field"><span>接手代號</span><input type="text" id="fCode" inputmode="numeric" maxlength="4"></label>',
    buttons: [{ label: '取消', value: false }, { label: '切換', value: true, primary: true }],
    validate: () => (/^\d{4}$/.test($('fCode').value.trim()) ? '' : '代號要是 4 位數字'),
    focus: 'fCode',
  });
  if (!v) return;
  const code = $('fCode').value.trim();
  let r = await act(btn, 'stage', { act: 'switch', code });
  if (r && r.code === 'needConfirm') {
    if (!(await confirmBox(r.title, r.message + '\n\n確定要切換嗎？', '切換', true))) return;
    r = await act(btn, 'stage', { act: 'switch', code, confirm: true });
  }
  showResult(r);
}

// ── 綁定事件 ────────────────────────────────────────

function bind() {
  let timer = null;
  $('q').addEventListener('input', () => {
    clearTimeout(timer);
    timer = setTimeout(() => search($('q').value, false), 400);
  });
  $('searchForm').addEventListener('submit', e => {
    e.preventDefault();
    clearTimeout(timer);
    search($('q').value, true);
  });
  $('results').addEventListener('click', e => {
    const b = e.target.closest('button[data-act]');
    if (b) personAct(b, b.dataset.act, b.dataset.id);
  });
  $('steps').addEventListener('click', e => {
    const b = e.target.closest('button[data-step]');
    if (!b || !S) return;
    preview = b.dataset.step === S.state ? '' : b.dataset.step;
    renderFlow();
  });
  $('backToNow').onclick = () => { preview = ''; renderFlow(); };
  document.querySelectorAll('details.sec').forEach(el => {
    el.addEventListener('toggle', () => {
      const id = el.dataset.sec;
      if (el.open !== layoutOpen[id]) { userOpen[id] = el.open; layoutOpen[id] = el.open; }
    });
  });
  $('addPerson').onclick = addPerson;
  $('nextPrize').onchange = async e => {
    const opt = e.target.selectedOptions[0];
    const name = opt && e.target.value ? opt.dataset.name : '';
    const r = await act(e.target, 'nextPrize', { name });
    if (r) showResult(r);
    e.target.blur();
  };
  $('forceHome').onclick = async e => {
    const btn = e.currentTarget;
    if (await confirmBox('強制前台回主頁？', '前台下一次回報時（約 5 秒內）會回到主頁。', '送出')) showResult(await act(btn, 'stage', { act: 'home' }));
  };
  $('forceSwitch').onclick = e => forceSwitch(e.currentTarget);
  $('runCheck').onclick = async e => showResult(await act(e.currentTarget, 'check', null, 90000));
  $('sec-winners').addEventListener('toggle', () => { if (S) renderWinners(); });
  $('winReload').onclick = () => loadWinners();
  $('winVoid').onchange = () => { if (wins) drawWinners(); };
  $('winCsv').onclick = e => withFreshWinners(e.currentTarget, downloadWinners);
  $('winPrint').onclick = e => withFreshWinners(e.currentTarget, printWinners);
  $('winList').addEventListener('click', e => { const b = e.target.closest('[data-win]'); if (b) editWinNote(b); });
  $('issues').addEventListener('click', e => { const li = e.target.closest('li'); if (li) li.classList.toggle('open'); });
  $('who').onclick = () => askName(false);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) refresh(); });
}

async function start() {
  if (!/^[\w-]{20,}$/.test(deployId) || !/^\w{16,}$/.test(key)) {
    block('連結不完整。請從 Sheet「摸彩系統 › 活動前 › 產生連結」複製完整的後台連結。');
    return;
  }
  bind();
  $('who').textContent = '操作者：' + (localStorage.getItem(WHO_KEY) || '—');
  if (!localStorage.getItem(WHO_KEY)) await askName(true);
  refresh();
}

start();
})();
