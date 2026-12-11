// 後台網頁：定時讀取狀態總覽，提供流程切換、人員查詢與操作、獎項、前台控制；所有寫入都由 GAS 檢查狀態後執行。
(() => {
'use strict';

const POLL_MS = 4000;
const STALE_SEC = 15;
const STATES = ['準備中', '報到中', '已截止', '已鎖定', '抽獎中', '已結束'];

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
    if (r && r.code === 'badKey') { block('後台連結已失效。\n請向系統管理者索取新的後台專屬連結（Sheet「摸彩系統 › 活動前 › 產生連結」）。'); throw new Error('badKey'); }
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

// buttons: [{ label, value, primary, danger }]；fields 內容由 body 提供，validate 回傳錯誤字串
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
  try {
    const r = await call('status', null, 30000);
    if (r && r.ok) {
      S = r;
      statusAt = Date.now();
      setConn(true);
      render();
    } else if (r) {
      setConn(false, r.message || '讀取狀態失敗');
    }
  } catch (err) {
    if (blocked) return;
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

const stateIdx = () => STATES.indexOf(S.state);

// 名單能不能改；可以改回傳空字串（跟 GAS 的 personBlock_ 相同）
function personBlock(needsCheckin) {
  const st = S.state;
  if (st === '準備中' && needsCheckin) return '還沒開始報到，要先按「開始報到」。';
  if (st === '已鎖定') return '已鎖定名單，要先「解除鎖定」才能改。';
  if (st === '抽獎中') return '已開始抽獎，名單不能再改。';
  if (st === '已結束') return '活動已結束。';
  return '';
}

function prizeBlock() {
  const st = S.state;
  if (st === '已鎖定') return '已鎖定名單，要先「解除鎖定」才能改獎項。';
  if (st === '抽獎中') return '已開始抽獎，獎項不能再改。';
  if (st === '已結束') return '活動已結束。';
  return '';
}

function render() {
  $('app').hidden = false;
  $('title').textContent = S.title || '（未設定活動名稱）';
  document.title = (S.title ? S.title + '｜' : '') + '摸彩系統 後台';
  if (S.sheetUrl) { $('sheetLink').href = S.sheetUrl; $('sheetLink').hidden = false; }
  renderFlow();
  renderAlerts();
  renderStats();
  renderPrizes();
  renderStage();
  renderChecks();
  const pb = personBlock(false);
  $('peopleNote').hidden = !pb;
  $('peopleNote').textContent = pb;
  $('addPerson').disabled = !!pb;
  $('addPerson').title = pb;
  $('simulate').disabled = S.state !== '報到中';
  $('simulate').title = S.state !== '報到中' ? '只有報到中可以用' : '';
  if (lastResults && lastResults.q === lastQuery) renderResults(lastResults);
}

function renderFlow() {
  const i = stateIdx();
  $('steps').innerHTML = STATES.map((s, j) => '<li class="' + (j < i ? 'done' : j === i ? 'cur' : '') + '">' + esc(s) + '</li>').join('');
  $('stateText').textContent = S.state;
  const hints = {
    '準備中': '報到頁還沒開放。開始報到後，員工才能掃 QR code 報到。',
    '報到中': '員工可以掃 QR code 報到。報到時間到了按「截止報到」。',
    '已截止': '未報到的人已經不能自己報到。確認名單後按「鎖定名單」，前台才能開始抽獎。',
    '已鎖定': '名單已鎖定，等前台抽出第一位就會自動進入「抽獎中」。要改名單或獎項，先「解除鎖定」。',
    '抽獎中': '前台抽獎中。全部抽完後按「結束活動」。',
    '已結束': '活動已結束，報到頁與前台都已關閉。要列印得獎名單，先按「整理得獎名單」。',
  };
  $('flowHint').textContent = hints[S.state] || '';

  const b = [];
  const add = (label, handler, cls) => b.push({ label, handler, cls });
  if (S.state === '準備中') add('開始報到', flowStart, 'primary big');
  if (S.state === '報到中') add('截止報到', el => flowSimple(el, 'close', '截止後，還沒報到的人就不能自己報到（之後仍可由後台補報到，直到鎖定名單）。'), 'primary big');
  if (S.state === '已截止') add('鎖定名單', el => flowSimple(el, 'lock'), 'primary big');
  if (S.state === '已鎖定') add('解除鎖定', el => flowSimple(el, 'unlock', '解除後回到「已截止」，可以修改人員與獎項，改完要再按「鎖定名單」，前台也要重新整理。'), '');
  if (S.state === '抽獎中') add('結束活動', flowEnd, 'danger big');
  if (S.state === '抽獎中' || S.state === '已結束') add('整理得獎名單', el => flowSimple(el, 'sort'), '');
  const box = $('flowBtns');
  box.innerHTML = '';
  b.forEach(x => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = 'btn ' + x.cls;
    el.textContent = x.label;
    el.onclick = () => x.handler(el);
    box.appendChild(el);
  });
  if (S.state === '已鎖定') {
    const span = document.createElement('span');
    span.className = 'muted';
    span.textContent = '等待前台開始抽獎';
    box.prepend(span);
  }
}

function renderAlerts() {
  const a = [];
  if (!S.deployed) a.push('還沒完成初始化（部署 ID 未設定），請系統管理者執行「活動前 › 初始化」。');
  if (S.snapshot.prizeChanged) a.push('獎項在鎖定後被修改，前台會拒絕抽獎。還沒開抽：解除鎖定 → 重新鎖定。已經開抽：把獎項分頁改回原樣。');
  if (S.stage.rejected > 0) a.push('舊前台補寫被拒 ' + S.stage.rejected + ' 筆：換電腦接手後，舊的那台有結果沒寫進來，請以台下看到的結果在得獎名單人工補登。');
  if (S.errors10 > 0) a.push('最近 10 分鐘有 ' + S.errors10 + ' 次系統錯誤，請通知系統管理者看 Log 分頁。');
  $('alerts').innerHTML = a.map(t => '<div class="alert">' + esc(t) + '</div>').join('');
}

function renderStats() {
  $('sChecked').textContent = S.stats.checked;
  $('sTotal').textContent = S.stats.total;
  $('sEligible').textContent = S.stats.eligible;
  const s = S.snapshot;
  $('snap').textContent = s.locked
    ? '名單已鎖定：版本 ' + s.version + '，抽獎池 ' + s.pool + ' 人，檢查碼 ' + s.hash + '（前台按 ? 看到的版本要一樣）'
    : '名單還沒鎖定';
}

function renderPrizes() {
  const pb = prizeBlock();
  $('prizeNote').hidden = !pb;
  $('prizeNote').textContent = pb;
  $('addPrize').disabled = !!pb;
  $('addPrize').title = pb;

  const sel = $('nextPrize');
  if (document.activeElement !== sel) {
    const undone = S.prizes.filter(p => p.name && p.status !== '已完成');
    const names = [];
    undone.forEach(p => { if (names.indexOf(p.name) < 0) names.push(p.name); });
    sel.innerHTML = '<option value="">照排序' + (S.defaultNext ? '（目前是：' + esc(S.defaultNext) + '）' : '') + '</option>' +
      names.map(n => '<option value="' + esc(n) + '">' + esc(n) + '</option>').join('') +
      (S.nextPrize && names.indexOf(S.nextPrize) < 0 ? '<option value="' + esc(S.nextPrize) + '">' + esc(S.nextPrize) + '（已抽完）</option>' : '');
    sel.value = S.nextPrize || '';
    sel.disabled = S.state === '已結束';
  }

  const next = S.nextPrize || S.defaultNext;
  const editing = document.activeElement && document.activeElement.closest && document.activeElement.closest('#prizeRows');
  if (editing) return;
  $('prizeRows').innerHTML = S.prizes.map(p => {
    const status = p.status || (S.snapshot.locked ? '未抽' : '—');
    const drawn = p.drawn != null && p.drawn > 0 && p.status !== '已完成' ? '（已抽 ' + p.drawn + '）' : '';
    const qty = pb
      ? '<span class="n">' + esc(p.qty) + '</span>'
      : '<span class="qty"><input type="number" min="1" max="10" value="' + esc(p.qty) + '" data-sort="' + esc(p.sort) + '" data-old="' + esc(p.qty) + '" aria-label="' + esc(p.name) + ' 數量"><button type="button" class="btn sm" data-save="' + esc(p.sort) + '" hidden>儲存</button></span>';
    return '<tr class="' + (p.status === '已完成' ? 'done' : '') + (p.name === next && p.status !== '已完成' ? ' isnext' : '') + '">' +
      '<td class="n">' + esc(p.sort) + '</td><td>' + esc(p.name) + (p.desc ? '<div class="muted small">' + esc(p.desc) + '</div>' : '') + '</td>' +
      '<td class="n">' + qty + '</td><td>' + esc(p.mode) + '</td><td>' + esc(status) + esc(drawn) + '</td></tr>';
  }).join('') || '<tr><td colspan="5" class="muted">獎項分頁還沒有獎項</td></tr>';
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
    ['舊前台補寫被拒', st.rejected ? st.rejected + ' 筆' : '—', st.rejected ? 'bad' : ''],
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

async function flowStart(btn) {
  let r = await act(btn, 'flow', { act: 'start' });
  if (r && r.code === 'leftover') {
    const v = await dialog({
      title: r.title, text: r.message + '\n\n「先清除資料」會清掉報到時間與得獎名單（可以先備份）；「保留並開始」會直接開始報到。',
      buttons: [{ label: '取消', value: null }, { label: '保留並開始', value: 'keep' }, { label: '先清除資料', value: 'clear', primary: true }],
    });
    if (v === 'clear') return clearData();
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
  const ok = await confirmBox('確定要結束活動？', '結束後：報到頁顯示「活動已結束」、前台專屬連結失效，這個動作不能復原。\n請確認所有獎項都已抽完。', '結束活動', true);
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
    return '<div class="person' + (removed ? ' removed' : '') + '" data-pid="' + esc(p.id) + '"><div>' +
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

// ── 獎項 ────────────────────────────────────────────

async function saveQty(sort) {
  const input = document.querySelector('#prizeRows input[data-sort="' + CSS.escape(sort) + '"]');
  const btn = document.querySelector('#prizeRows button[data-save="' + CSS.escape(sort) + '"]');
  const r = await act(btn, 'prize', { sort, qty: Number(input.value) });
  if (r && r.ok) toast(r.message); else if (r) { showResult(r); input.value = input.dataset.old; }
  btn.hidden = true;
  input.blur();
  renderPrizes();
}

async function addPrize() {
  const v = await dialog({
    title: '新增獎項（加碼）',
    html: '<label class="field"><span>獎項名稱 *</span><input type="text" id="pName"></label>' +
      '<label class="field"><span>獎項說明（選填）</span><input type="text" id="pDesc"></label>' +
      '<div class="two"><label class="field"><span>數量 *（1～10）</span><input type="number" id="pQty" min="1" max="10" value="1"></label>' +
      '<label class="field"><span>抽法 *</span><select id="pMode"><option>一次抽完</option><option>逐個抽出</option></select></label></div>' +
      '<p class="muted small">會排在目前最後一個獎項之後。要放獎品照片，請到素材資料夾放檔案，再到 Sheet 填照片檔名。</p>',
    buttons: [{ label: '取消', value: false }, { label: '新增', value: true, primary: true }],
    validate: () => {
      if (!$('pName').value.trim()) return '要填獎項名稱';
      const n = Number($('pQty').value);
      if (!(n >= 1 && n <= 10 && Math.floor(n) === n)) return '數量要是 1～10 的整數，超過 10 份請拆成兩個獎項';
      return '';
    },
    focus: 'pName',
  });
  if (!v) return;
  showResult(await act($('addPrize'), 'addPrize', { name: $('pName').value, desc: $('pDesc').value, qty: Number($('pQty').value), mode: $('pMode').value }));
}

// ── 前台、資料檢查、進階 ─────────────────────────────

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

async function clearData() {
  const v = await dialog({
    title: '清除資料',
    html: '<p><b>會清除</b>：報到時間、中獎獎項、得獎名單、前台狀態、名單快照、操作紀錄<br><b>不會清除</b>：人員名單、獎項、設定、Log<br>系統回到「準備中」，前台需要重新開啟。</p>' +
      '<label class="field"><span>請輸入「確定清除」</span><input type="text" id="fClear" autocomplete="off"></label>' +
      '<label class="check"><input type="checkbox" id="fBackup" checked><span>清除前先備份（整份 Sheet 複製到「備份」資料夾）。彩排時可以不勾，避免備份堆積。</span></label>',
    buttons: [{ label: '取消', value: false }, { label: '清除', value: true, danger: true }],
    validate: () => ($('fClear').value.trim() === '確定清除' ? '' : '請輸入「確定清除」'),
    focus: 'fClear',
  });
  if (!v) return;
  showResult(await act($('clearData'), 'advanced', { act: 'clear', text: $('fClear').value, backup: $('fBackup').checked }, 120000));
  if (lastQuery) search(lastQuery, false);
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
  $('addPerson').onclick = addPerson;
  $('addPrize').onclick = addPrize;
  $('nextPrize').onchange = async e => {
    const r = await act(e.target, 'nextPrize', { name: e.target.value });
    if (r) showResult(r);
    e.target.blur();
  };
  $('prizeRows').addEventListener('input', e => {
    const input = e.target.closest('input[data-sort]');
    if (!input) return;
    const btn = document.querySelector('#prizeRows button[data-save="' + CSS.escape(input.dataset.sort) + '"]');
    btn.hidden = input.value === input.dataset.old;
  });
  $('prizeRows').addEventListener('keydown', e => {
    const input = e.target.closest('input[data-sort]');
    if (input && e.key === 'Enter') { e.preventDefault(); saveQty(input.dataset.sort); }
    if (input && e.key === 'Escape') { input.value = input.dataset.old; input.blur(); renderPrizes(); }
  });
  $('prizeRows').addEventListener('click', e => {
    const b = e.target.closest('button[data-save]');
    if (b) saveQty(b.dataset.save);
  });
  $('forceHome').onclick = async e => {
    const btn = e.currentTarget;
    if (await confirmBox('強制前台回主頁？', '前台下一次回報時（約 5 秒內）會回到主頁。', '送出')) showResult(await act(btn, 'stage', { act: 'home' }));
  };
  $('forceSwitch').onclick = e => forceSwitch(e.currentTarget);
  $('runCheck').onclick = async e => showResult(await act(e.currentTarget, 'check', null, 90000));
  $('simulate').onclick = async e => {
    const btn = e.currentTarget;
    if (await confirmBox('模擬全員報到？', '會把所有「可否摸彩＝是」、沒有移除、還沒報到的人填上目前時間。\n只用在彩排，正式活動不要按。', '模擬報到', true)) {
      showResult(await act(btn, 'advanced', { act: 'simulate' }, 90000));
    }
  };
  $('clearData').onclick = clearData;
  $('issues').addEventListener('click', e => { const li = e.target.closest('li'); if (li) li.classList.toggle('open'); });
  $('who').onclick = () => askName(false);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) refresh(); });
}

async function start() {
  if (!/^[\w-]{20,}$/.test(deployId) || !/^\w{16,}$/.test(key)) {
    block('連結不完整。請從 Sheet「摸彩系統 › 活動前 › 產生連結」複製完整的後台專屬連結。');
    return;
  }
  bind();
  $('who').textContent = '操作者：' + (localStorage.getItem(WHO_KEY) || '—');
  if (!localStorage.getItem(WHO_KEY)) await askName(true);
  refresh();
}

start();
})();
