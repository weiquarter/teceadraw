// 活動準備網頁：承辦人在活動前填活動資訊、名單、獎項、圖片，檢查資料、取得連結與彩排；資料都存在 Sheet，寫入由 GAS 檢查後執行。
(() => {
'use strict';

const REQUIRED_BUILD = 18;
const TABS_BUILD = 20;
const PAGE_SIZE = 50;
const MAX_PRIZES = 200;
const MODES = [['一次抽完', '所有名字一起停下'], ['逐個抽出', '一位一位抽，適合大獎']];
const MODE_NAMES = MODES.map(m => m[0]);
const PALETTES = {
  '草莓牛奶': { bg: '#FFF5F3', primary: '#F6B8C6', secondary: '#B9E2D3', ink: '#3E3236' },
  '薄荷檸檬': { bg: '#F3FAF6', primary: '#A6DCC8', secondary: '#FFE3A1', ink: '#293F3A' },
  '薰衣草藍莓': { bg: '#F6F4FB', primary: '#C9BCEB', secondary: '#B5D3F0', ink: '#312E45' },
};
const REELS = [['A 跳字', '名字快速跳動，慢慢停下'], ['B 直向轉輪', '名字由下往上捲動'], ['C 翻牌', '卡片翻面露出名字']];
const TEXTS = [
  ['提示_報到成功', '報到完成'], ['提示_請截圖', '報到完成下方小字'], ['提示_具抽獎資格', '可以抽獎的人'], ['提示_無抽獎資格', '不能抽獎的人'],
  ['提示_查無工號', '找不到工號'], ['提示_系統準備中', '還沒開始報到'], ['提示_報到已截止', '報到截止後'], ['提示_活動已結束', '活動結束後'],
];
const IMAGES = [
  ['home', '圖片_主頁背景', '主頁背景', '1920×1080，右下角留空給報到 QR code'],
  ['prize', '圖片_獎項頁背景', '獎項頁背景', '1920×1080，左邊會放獎品照片，右邊放獎項名稱'],
  ['draw', '圖片_抽獎頁背景', '抽獎頁背景', '1920×1080，上方會被獎項名稱蓋住'],
  ['logo', '圖片_Logo', 'Logo', '透明背景的 PNG，寬 600 以上'],
];
const STEPS = [
  ['info', '活動資訊'], ['people', '名單'], ['prizes', '獎項'], ['images', '畫面圖片'],
  ['check', '資料檢查'], ['links', '連結與 QR code'], ['rehearse', '彩排'],
];

const params = new URLSearchParams(location.search);
const deployId = params.get('e') || '';
const key = params.get('k') || '';
const API = 'https://script.google.com/macros/s/' + encodeURIComponent(deployId) + '/exec';
const WHO_KEY = 'td-admin:who';

const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const photoKey = s => String(s || '').trim().replace(/\.[^.]+$/, '').toLowerCase();
const clone = x => JSON.parse(JSON.stringify(x));

let D = null;               // 後台目前的資料
let step = 'info';
let info = {};              // 活動資訊的草稿
let prizes = [];            // 獎項的草稿
let paste = null;           // 貼上名單的預覽
let prizePaste = null;      // 貼上獎項的預覽
let peopleView = { q: '', page: 0, only: '', rows: null };
let links = null;
let checked = false;        // 這次打開網頁後，資料改完有沒有重新檢查過
let busy = 0;
const imgCache = {};        // 圖片 id → data URL 的 Promise

// ── 呼叫 GAS ─────────────────────────────────────────

async function call(op, data, timeoutMs) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs || 60000);
  try {
    const res = await fetch(API, {
      method: 'POST', signal: ctrl.signal, headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(Object.assign({ a: 'prep', op, k: key, who: localStorage.getItem(WHO_KEY) || '' }, data || {})),
    });
    const r = await res.json();
    if (r && r.code === 'badKey') { block('連結已失效。活動準備和後台現在共用同一條連結，\n請向系統管理者索取新的後台連結（Sheet「摸彩系統 › 活動前 › 產生連結」）。'); throw new Error('blocked'); }
    if (r && r.code === 'badAction' && op === 'load') { block('後台程式版本太舊，還沒有活動準備網頁的功能。\n請系統管理者到 Apps Script「管理部署作業」編輯現有部署、版本選最新。'); throw new Error('blocked'); }
    return r;
  } finally {
    clearTimeout(timer);
  }
}

// 寫入動作：按鈕顯示處理中；失敗時說明，成功回傳結果
async function act(btn, op, data, timeoutMs) {
  const label = btn && btn.textContent;
  busy++;
  if (btn) { btn.disabled = true; btn.classList.add('busy'); btn.textContent = '處理中…'; }
  try {
    const r = await call(op, data, timeoutMs);
    if (!r.ok && r.code !== 'leftover') { await dialog({ title: r.title || '沒有完成', text: r.message }); }
    return r;
  } catch (err) {
    if (err.message !== 'blocked') toast('連不到後台，不確定這次有沒有完成。請按右上角「重新整理」確認。', true);
    return null;
  } finally {
    busy--;
    if (btn) { btn.disabled = false; btn.classList.remove('busy'); btn.textContent = label; }
  }
}

function block(text) {
  $('app').hidden = true;
  $('loading').hidden = true;
  $('saveBar').hidden = true;
  $('block').hidden = false;
  $('block').textContent = text;
}

// ── 提示與對話框 ─────────────────────────────────────

function toast(text, bad) {
  const el = document.createElement('div');
  el.className = 'toast' + (bad ? ' bad' : '');
  el.textContent = text;
  $('toasts').replaceChildren(el);
  setTimeout(() => el.remove(), bad ? 7000 : 4000);
}

function dialog({ title, text, html, buttons, validate, focus }) {
  return new Promise(resolve => {
    const d = $('dlg');
    $('dlgTitle').textContent = title || '';
    if (html != null) $('dlgBody').innerHTML = html; else $('dlgBody').textContent = text || '';
    $('dlgErr').hidden = true;
    const box = $('dlgBtns');
    box.innerHTML = '';
    let result = null;
    (buttons || [{ label: '知道了', value: true, primary: true }]).forEach(b => {
      const el = document.createElement('button');
      el.type = 'button';
      el.className = 'btn' + (b.primary ? ' primary' : '') + (b.danger ? ' danger' : '');
      el.textContent = b.label;
      el.onclick = () => {
        const msg = b.value && validate ? validate() : '';
        if (msg) { $('dlgErr').textContent = msg; $('dlgErr').hidden = false; return; }
        result = b.value;
        d.close();
      };
      box.appendChild(el);
    });
    d.onclose = () => resolve(result);
    $('dlgForm').onsubmit = e => { e.preventDefault(); const p = box.querySelector('.primary, .danger'); if (p) p.click(); };
    d.showModal();
    if (focus && $(focus)) $(focus).focus();
  });
}

const confirmBox = (title, text, ok, danger) =>
  dialog({ title, text, buttons: [{ label: '取消', value: false }, { label: ok, value: true, primary: !danger, danger: !!danger }] });

async function askName(required) {
  const cur = localStorage.getItem(WHO_KEY) || '';
  const v = await dialog({
    title: '請輸入你的名字',
    html: '<p>每次修改都會記下是誰改的，方便之後查。</p><label class="field"><span>名字</span><input type="text" id="fWho" maxlength="20" value="' + esc(cur) + '"></label>',
    buttons: (required ? [] : [{ label: '取消', value: false }]).concat({ label: required ? '開始' : '儲存', value: true, primary: true }),
    validate: () => ($('fWho').value.trim() ? '' : '請輸入名字'),
    focus: 'fWho',
  });
  if (v) localStorage.setItem(WHO_KEY, $('fWho').value.trim());
  else if (required && !cur) return askName(true);
  $('who').textContent = '操作者：' + localStorage.getItem(WHO_KEY);
}

// ── 載入與共用狀態 ───────────────────────────────────

async function load() {
  $('reload').disabled = true;
  try {
    const r = await call('load');
    if (!r.ok) { block(r.message || '讀取失敗，請重新整理頁面。'); return; }
    if (r.build < REQUIRED_BUILD) { block('後台程式版本太舊，請系統管理者更新部署。'); return; }
    D = r;
    info = clone(D.settings);
    prizes = clone(D.prizes);
    paste = null;
    prizePaste = null;
    links = null;
    checked = false;
    $('loading').hidden = true;
    $('block').hidden = true;
    $('app').hidden = false;
    render();
  } catch (err) {
    if (err.message === 'blocked') return;
    if (D) toast('連不到後台，請檢查網路後再試一次。', true);
    else block('連不到後台。請檢查網路，再重新整理這個頁面。');
  } finally {
    $('reload').disabled = false;
  }
}

// 目前階段還能不能改；可以改回傳空字串
function locked(what) {
  const ok = { people: ['準備中'], prizes: ['準備中', '報到中'], info: ['準備中', '報到中', '已截止'] }[what];
  if (ok.indexOf(D.state) >= 0) return '';
  if (what === 'people' && D.state === '報到中') return '報到已經開始，名單不能整批改。要新增或移除人員，請到最上面的「活動當天」用「人員」處理；要整批改，先在那裡按「退回準備中」。';
  return '目前是「' + D.state + '」，這裡只能看，不能改。如果這是彩排，請到「彩排」清除資料，就會回到準備中。';
}
const lockOf = s => (s === 'info' || s === 'images' ? locked('info') : s === 'people' || s === 'prizes' ? locked(s) : '');

function infoChanges() {
  return Object.keys(info).filter(k => (info[k] || '') !== (D.settings[k] || ''));
}
const prizesDirty = () => JSON.stringify(prizes) !== JSON.stringify(D.prizes);
const dirtyOf = s => (s === 'info' ? infoChanges().length > 0 : s === 'prizes' ? prizesDirty() : false);

const activePeople = () => D.people.filter(p => p.reg !== '移除');

function peopleErrors() {
  const first = {};
  const out = {};
  D.people.forEach(p => {
    const e = [];
    if (!p.unit || !p.id || !p.name) e.push('資料不完整');
    if (p.eligible !== '是' && p.eligible !== '否') e.push('可否摸彩沒填');
    if (p.id && first[p.id]) e.push('工號重複');
    else if (p.id) first[p.id] = p.row;
    if (e.length) out[p.row] = e.join('、');
  });
  return out;
}

function prizeError(p) {
  if (!p.name.trim()) return '請填獎項名稱';
  if (!(p.qty >= 1 && Math.floor(p.qty) === p.qty)) return '數量要是 1 以上的整數';
  if (p.qty > 10) return '一組最多 10 份，請拆成幾組';
  if (MODE_NAMES.indexOf(p.mode) < 0) return '請選擇抽法';
  if (/^[=＝]/.test(p.name + '') || /^[=＝]/.test(p.desc)) return '內容不能用等號開頭';
  return '';
}

// 步驟旁的狀態：done 完成、bad 要處理、空白是還沒做
function stepStatus(s) {
  if (dirtyOf(s)) return ['bad', '還沒儲存'];
  if (s === 'info') return D.settings['活動名稱'] && D.settings['活動名稱'] !== '活動名稱' ? ['done', D.settings['活動名稱']] : ['', '還沒填活動名稱'];
  if (s === 'people') {
    const bad = Object.keys(peopleErrors()).length;
    const n = activePeople().length;
    return !n ? ['', '還沒有名單'] : bad ? ['bad', bad + ' 筆要修正'] : ['done', n + ' 人'];
  }
  if (s === 'prizes') {
    const total = D.prizes.reduce((a, p) => a + (p.qty || 0), 0);
    return !D.prizes.length ? ['', '還沒有獎項'] : D.prizes.some(prizeError) ? ['bad', '有獎項要修正'] : ['done', D.prizes.length + ' 個，共 ' + total + ' 份'];
  }
  if (s === 'images') {
    const n = IMAGES.filter(x => imageOf(D.settings[x[1]])).length;
    return n ? ['done', '已放 ' + n + ' 張'] : ['', '可以跳過'];
  }
  if (s === 'check') {
    if (!checked) return ['', '改完資料後按一次'];
    const n = D.checks.rows.filter(r => r[0] === '錯誤').length;
    return n ? ['bad', n + ' 個錯誤'] : ['done', '沒有錯誤'];
  }
  if (s === 'links') return D.deployed ? ['', '給員工與操作員'] : ['bad', '還不能產生'];
  if (D.state !== '準備中') return ['bad', '目前：' + D.state];
  return D.leftover.checkins || D.leftover.winners ? ['bad', '彩排資料還沒清除'] : ['', '活動前走一次'];
}

function go(s) {
  step = s;
  render();
  window.scrollTo(0, 0);
}

// 兩個頁面共用同一把金鑰；部署版本夠新才顯示分頁
function renderTabs(build) {
  $('tabs').hidden = !(build >= TABS_BUILD);
  $('tabPrep').href = '../prep/' + location.search;
  $('tabAdmin').href = '../admin/' + location.search;
}

function render() {
  renderTabs(D.build);
  $('title').textContent = D.settings['活動名稱'] || '（未設定活動名稱）';
  $('stateChip').hidden = false;
  $('stateChip').textContent = '目前：' + D.state;
  $('stateChip').classList.toggle('live', D.state !== '準備中');
  renderNav();
  const note = lockOf(step);
  $('stateNote').hidden = !note;
  $('stateNote').textContent = note;
  $('view').innerHTML = VIEWS[step]();
  $('view').className = 'v-' + step + (note ? ' readonly' : '');
  if (note && step !== 'people') $('view').querySelectorAll('input, textarea, select, button').forEach(el => { el.disabled = true; });
  if (AFTER[step]) AFTER[step]();
  const i = STEPS.findIndex(x => x[0] === step);
  $('foot').innerHTML = (i > 0 ? '<button type="button" class="btn" data-go="' + STEPS[i - 1][0] + '">上一步</button>' : '<span></span>') +
    (i < STEPS.length - 1 ? '<button type="button" class="btn next-btn" data-go="' + STEPS[i + 1][0] + '">下一步：' + STEPS[i + 1][1] + '</button>' : '');
  hydrateImages();
}

function renderNav() {
  $('nav').innerHTML = STEPS.map(([id, label]) => {
    const st = stepStatus(id);
    return '<li><button type="button" data-go="' + id + '" class="' + st[0] + (id === step ? ' cur' : '') + '"' + (id === step ? ' aria-current="step"' : '') + '>' +
      '<b>' + label + '</b><span>' + esc(st[1]) + '</span></button></li>';
  }).join('');
  renderSaveBar();
}

function renderSaveBar() {
  const on = dirtyOf(step) && !(step === 'prizes' && prizePaste);
  $('saveBar').hidden = !on;
  document.body.classList.toggle('has-save', on);
  if (!on) return;
  const bad = step === 'prizes' ? prizes.findIndex(prizeError) : -1;
  $('saveText').textContent = bad >= 0 ? '第 ' + (bad + 1) + ' 個獎項還沒填好' : '有修改還沒儲存';
  $('saveBtn').disabled = bad >= 0;
}

// ── 圖片 ────────────────────────────────────────────

const imageOf = name => (name ? D.images.find(x => x.key === photoKey(name)) : null);

function imageUrl(id) {
  if (!imgCache[id]) {
    imgCache[id] = call('image', { id }).then(r => (r.ok ? 'data:' + r.mime + ';base64,' + r.data : ''));
    imgCache[id].catch(() => { delete imgCache[id]; });
  }
  return imgCache[id];
}

// 畫面上有 data-img 的元素，圖片載好後填進去
function hydrateImages() {
  document.querySelectorAll('[data-img]').forEach(el => {
    imageUrl(el.dataset.img).then(url => {
      if (url) { el.style.backgroundImage = 'url("' + url + '")'; el.classList.add('loaded'); }
    }).catch(() => {});
  });
}

function pickFile() {
  return new Promise(resolve => {
    const f = document.createElement('input');
    f.type = 'file';
    f.accept = 'image/png,image/jpeg,image/webp';
    f.onchange = () => resolve(f.files[0] || null);
    f.oncancel = () => resolve(null);
    f.click();
  });
}

// 縮到投影用的大小再上傳；Logo 保留透明背景
async function shrink(file, role) {
  let bmp;
  try { bmp = await createImageBitmap(file); } catch (err) { throw new Error('這個檔案打不開，請改用 JPG 或 PNG 圖片。'); }
  const max = role === 'photo' || role === 'logo' ? [1200, 1200] : [1920, 1920];
  const k = Math.min(1, max[0] / bmp.width, max[1] / bmp.height);
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(bmp.width * k));
  c.height = Math.max(1, Math.round(bmp.height * k));
  const g = c.getContext('2d');
  const mime = role === 'logo' ? 'image/png' : 'image/jpeg';
  if (mime === 'image/jpeg') { g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); }
  g.drawImage(bmp, 0, 0, c.width, c.height);
  const url = c.toDataURL(mime, 0.88);
  let warn = '';
  const ratio = bmp.width / bmp.height;
  if (role !== 'photo' && role !== 'logo' && Math.abs(ratio - 16 / 9) > 0.05) warn = '這張圖不是 16:9，投影時上下或左右會被裁掉。';
  else if (role !== 'photo' && role !== 'logo' && bmp.width < 1600) warn = '這張圖比較小，投影時可能會模糊。';
  else if (role === 'photo' && Math.min(bmp.width, bmp.height) < 600) warn = '這張照片比較小，投影時可能會模糊。';
  return { url, mime, data: url.split(',')[1], warn };
}

async function upload(btn, role, label) {
  const file = await pickFile();
  if (!file) return null;
  let img;
  try { img = await shrink(file, role); } catch (err) { dialog({ title: '不能用這張圖', text: err.message }); return null; }
  const r = await act(btn, 'upload', { role, label, mime: img.mime, data: img.data }, 90000);
  if (!r || !r.ok) return null;
  D.images.push(r.image);
  imgCache[r.image.id] = Promise.resolve(img.url);
  toast(img.warn ? '已上傳。' + img.warn : '已上傳', !!img.warn);
  return r;
}

// ── 1 活動資訊 ───────────────────────────────────────

const field = (label, html, hint) => '<label class="field"><span>' + label + '</span>' + html + (hint ? '<small>' + hint + '</small>' : '') + '</label>';
const infoInput = (k, max) => '<input type="text" data-info="' + esc(k) + '" maxlength="' + max + '" value="' + esc(info[k]) + '">';

function radioCards(k, list) {
  return '<div class="cards">' + list.map(([v, desc, extra]) =>
    '<label class="rcard"><input type="radio" name="r-' + esc(k) + '" data-info="' + esc(k) + '" value="' + esc(v) + '"' + (info[k] === v ? ' checked' : '') + '>' +
    (extra || '') + '<b>' + esc(v.replace(/^[A-C] /, '')) + '</b>' + (desc ? '<small>' + desc + '</small>' : '') + '</label>').join('') + '</div>';
}

function viewInfo() {
  const swatch = p => '<span class="sw"><i style="background:' + p.bg + '"></i><i style="background:' + p.primary + '"></i><i style="background:' + p.secondary + '"></i></span>';
  return '<h2>活動資訊</h2><div class="split"><div>' +
    field('活動名稱', infoInput('活動名稱', 40), '報到頁和投影畫面的大標題，例如「2027 春酒」') +
    field('日期、地點', infoInput('副標題', 60), '顯示在活動名稱下面，可以空白') +
    '<h3>配色</h3>' + radioCards('配色主題', Object.keys(PALETTES).map(k => [k, '', swatch(PALETTES[k])])) +
    '<h3>抽獎動畫</h3>' + radioCards('拉霸樣式', REELS) +
    '<details class="more-box"><summary>修改報到頁的提示文字</summary>' + TEXTS.map(t => field(t[1], infoInput(t[0], 40))).join('') + '</details>' +
    '</div><aside class="preview-box"><p>預覽</p><div id="preview"></div></aside></div>';
}

function drawPreview() {
  const box = $('preview');
  if (!box) return;
  const p = PALETTES[info['配色主題']] || PALETTES['草莓牛奶'];
  const hex = v => (/^#[0-9a-f]{6}$/i.test(v || '') ? v : '');
  const c = {
    bg: hex(info['背景色']) || p.bg, primary: hex(info['主色']) || p.primary,
    secondary: hex(info['輔色']) || p.secondary, ink: hex(info['文字色']) || p.ink,
  };
  const t = esc(info['活動名稱'] || '活動名稱');
  const sub = esc(info['副標題']);
  box.style.cssText = '--bg:' + c.bg + ';--primary:' + c.primary + ';--secondary:' + c.secondary + ';--ink:' + c.ink;
  box.innerHTML =
    '<div class="pv-screen"><b>' + t + '</b><span>' + sub + '</span><i>QR code</i></div><small>投影主頁</small>' +
    '<div class="pv-phone"><b>' + t + '</b><span>' + sub + '</span><div><strong>' + esc(info['提示_報到成功']) + '</strong><em>王○明</em><span>（業務部）</span>' +
    '<mark>' + esc(info['提示_具抽獎資格']) + '</mark><span>' + esc(info['提示_請截圖']) + '</span></div></div><small>員工報到完成的手機畫面</small>';
}

async function saveInfo(btn) {
  const values = {};
  infoChanges().forEach(k => { values[k] = info[k]; });
  const r = await act(btn, 'settings', { values });
  if (!r || !r.ok) return;
  D.settings = r.settings;
  info = clone(D.settings);
  toast('已儲存');
  render();
}

// ── 2 名單 ──────────────────────────────────────────

function viewPeople() {
  if (paste) return viewPaste();
  const why = locked('people');
  const n = D.people.length;
  const act = activePeople();
  const top = why ? '' : '<div class="row-btns"><button type="button" class="btn' + (n ? '' : ' primary big') + '" data-do="paste">從 Excel 貼上名單</button>' +
    '<button type="button" class="btn" data-do="addPerson">新增一個人</button></div>';
  if (!n) return '<h2>名單</h2><div class="empty-box"><p>還沒有名單。把 Excel 裡的名單複製過來就可以。</p>' + top + '</div>';
  return '<h2>名單</h2><p class="lead">' + act.length + ' 人會參加，其中 ' + act.filter(p => p.eligible === '是').length + ' 人可以抽獎。</p>' + top +
    '<div class="tools"><input type="search" id="pq" placeholder="找工號、姓名或單位" aria-label="搜尋名單" value="' + esc(peopleView.q) + '">' +
    '<select id="ponly" aria-label="篩選"><option value="">全部</option><option value="bad">要修正的</option><option value="no">不能抽獎的</option><option value="out">已移除的</option></select></div>' +
    '<div id="plist"></div>';
}

function drawPeople() {
  const box = $('plist');
  if (!box) return;
  const errs = peopleErrors();
  const q = peopleView.q.trim();
  const qid = PASTE.normId(q);
  const only = peopleView.only;
  const rows = peopleView.rows;
  const list = D.people.filter(p =>
    (!q || p.id.indexOf(qid) >= 0 || p.name.indexOf(q) >= 0 || p.unit.indexOf(q) >= 0) &&
    (only !== 'bad' || errs[p.row]) && (only !== 'no' || p.eligible === '否') && (only !== 'out' || p.reg === '移除') &&
    (!rows || rows.indexOf(p.row) >= 0));
  const pages = Math.max(1, Math.ceil(list.length / PAGE_SIZE));
  peopleView.page = Math.min(peopleView.page, pages - 1);
  const from = peopleView.page * PAGE_SIZE;
  const ro = !!locked('people');
  $('ponly').value = only;
  box.innerHTML =
    (rows ? '<p class="note">只顯示檢查結果提到的 ' + list.length + ' 人。<button type="button" class="btn sm" data-do="allRows">顯示全部</button></p>' : '') +
    (list.length ? '<div class="table-wrap"><table class="ptable people"><thead><tr><th>工號</th><th>姓名</th><th>單位</th><th>抽獎</th><th></th></tr></thead><tbody>' +
      list.slice(from, from + PAGE_SIZE).map(p => {
        const out = p.reg === '移除';
        return '<tr class="' + (out ? 'out' : errs[p.row] ? 'bad' : '') + '"><td class="n">' + esc(p.id || '—') + '</td><td><b>' + esc(p.name || '—') + '</b>' +
          (errs[p.row] ? '<div class="why">' + esc(errs[p.row]) + '</div>' : '') + '</td><td>' + esc(p.unit || '—') + '</td><td class="nowrap">' + (out ? '已移除' : p.eligible === '是' ? '可以' : p.eligible === '否' ? '不可以' : '沒填') + '</td>' +
          '<td class="acts">' + (ro ? '' : out ? '<button type="button" class="btn sm" data-do="restore" data-row="' + p.row + '">恢復</button>'
            : '<button type="button" class="btn sm" data-do="editPerson" data-row="' + p.row + '">修改</button><button type="button" class="btn sm" data-do="remove" data-row="' + p.row + '">移除</button>') + '</td></tr>';
      }).join('') + '</tbody></table></div>' : '<p class="muted center">沒有符合的人</p>') +
    (pages > 1 ? '<div class="pager"><button type="button" class="btn sm" data-do="prev"' + (peopleView.page ? '' : ' disabled') + '>上一頁</button><span>第 ' + (peopleView.page + 1) + ' / ' + pages + ' 頁，共 ' + list.length + ' 人</span>' +
      '<button type="button" class="btn sm" data-do="next"' + (peopleView.page < pages - 1 ? '' : ' disabled') + '>下一頁</button></div>' : '');
}

async function editPerson(btn, p) {
  const v = p || { unit: '', id: '', name: '', eligible: '是', county: '', dept: '' };
  const inp = (id, label, val) => '<label class="field"><span>' + label + '</span><input type="text" id="' + id + '" value="' + esc(val) + '"></label>';
  const ok = await dialog({
    title: p ? '修改人員' : '新增一個人',
    html: '<div class="two">' + inp('eId', '工號 *', v.id) + inp('eName', '姓名 *', v.name) + '</div>' + inp('eUnit', '單位 *', v.unit) +
      '<div class="field"><span>可以抽獎嗎 *</span><div class="radios"><label><input type="radio" name="eElig" value="是"' + (v.eligible !== '否' ? ' checked' : '') + '> 可以</label>' +
      '<label><input type="radio" name="eElig" value="否"' + (v.eligible === '否' ? ' checked' : '') + '> 不可以，只報到</label></div></div>' +
      '<div class="two">' + inp('eCounty', '縣市（可以不填）', v.county) + inp('eDept', '部門（可以不填）', v.dept) + '</div>',
    buttons: [{ label: '取消', value: false }, { label: '儲存', value: true, primary: true }],
    validate: () => {
      const id = PASTE.normId($('eId').value);
      if (!id || !$('eName').value.trim() || !$('eUnit').value.trim()) return '工號、姓名、單位都要填';
      const dup = D.people.find(x => x.id === id && (!p || x.row !== p.row));
      return dup ? '工號 ' + id + ' 已經是 ' + dup.name + '（' + dup.unit + '）' : '';
    },
    focus: 'eId',
  });
  if (!ok) return;
  const person = {
    id: $('eId').value, name: $('eName').value, unit: $('eUnit').value, county: $('eCounty').value, dept: $('eDept').value,
    eligible: document.querySelector('input[name=eElig]:checked').value,
  };
  savedPeople(await act(btn, 'person', { act: 'save', row: p ? p.row : 0, oldId: p ? p.id : '', person }));
}

function savedPeople(r) {
  if (!r || !r.ok) return false;
  D.people = r.people;
  checked = false;
  toast(r.message);
  render();
  return true;
}

// ── 貼上名單 ─────────────────────────────────────────

function viewPaste() {
  if (!paste.rows) {
    return '<h2>從 Excel 貼上名單</h2><ol class="how"><li>在 Excel 選取名單，連標題那一列一起選，按 Ctrl + C</li><li>點下面的框框，按 Ctrl + V</li></ol>' +
      '<textarea id="pasteBox" rows="8" placeholder="貼在這裡" aria-label="貼上名單"></textarea>' +
      '<p class="muted">要有單位、工號、姓名三欄，順序不拘。貼上後會先給你看結果，確認才會存。</p>' +
      '<div class="row-btns"><button type="button" class="btn" data-do="pasteCancel">取消</button></div>';
  }
  const P = paste;
  const need = [['unit', '單位'], ['id', '工號'], ['name', '姓名']].filter(f => P.map.indexOf(f[0]) < 0).map(f => f[1]);
  const existing = {};
  D.people.forEach(p => { if (p.id) existing[p.id] = p; });
  const base = { header: P.header, map: P.map, blankAs: P.blankAs, existing };
  const short = PASTE.shortIds(PASTE.check(P.rows, base).map(p => p.id));
  const list = PASTE.check(P.rows, Object.assign({ pad: P.pad ? short.len : 0 }, base));
  P.good = list.filter(p => !p.errors.length);
  P.bad = list.filter(p => p.errors.length);
  const blanks = list.filter(p => !p.raw).length;
  const upd = P.good.filter(p => p.exists).length;

  const cols = P.map.map((f, i) => '<th><select data-col="' + i + '" class="' + (f ? '' : 'skip') + '" aria-label="第 ' + (i + 1) + ' 欄是什麼"><option value="">不匯入</option>' +
    PASTE.FIELDS.map(x => '<option value="' + x[0] + '"' + (x[0] === f ? ' selected' : '') + '>' + x[1] + '</option>').join('') + '</select></th>').join('');
  const show = P.bad.concat(P.good).slice(0, 60);
  const body = show.map(p => '<tr class="' + (p.errors.length ? 'bad' : '') + '"><td class="nowrap">' + (p.errors.length ? '<span class="why">' + esc(p.errors.join('；')) + '</span>' : need.length ? '' : p.exists ? '已在名單' : '可以匯入') + '</td>' +
    P.map.map((f, i) => '<td class="' + (f ? '' : 'skip') + '">' + esc(f === 'id' ? p.id : f === 'eligible' ? (p.raw && p.eligible ? p.eligible : p.raw) : P.rows[p.line - 1][i]) + '</td>').join('') + '</tr>').join('');

  return '<h2>確認名單</h2>' +
    (need.length ? '<p class="note">還不知道哪一欄是「' + need.join('」「') + '」。請在表格最上面一排選好。</p>'
      : '<p class="lead"><b>' + P.good.length + ' 人可以匯入</b>' + (P.bad.length ? '，<b class="bad-t">' + P.bad.length + ' 列有問題</b>（會跳過，列在最前面）' : '') + '</p>') +
    '<div class="opts">' +
    (!need.length && short.n ? '<label class="check"><input type="checkbox" data-opt="pad"' + (P.pad ? ' checked' : '') + '><span>有 ' + short.n + ' 個工號比別人短，可能掉了開頭的 0。幫我補成 ' + short.len + ' 碼</span></label>' : '') +
    (!need.length && blanks ? '<div class="check"><span>' + (P.map.indexOf('eligible') < 0 ? '名單沒有「可否摸彩」這一欄，全部當作：' : '有 ' + blanks + ' 人沒填「可否摸彩」，當作：') + '</span>' +
      ['是', '否'].map(v => '<label><input type="radio" name="blankAs" data-opt="blankAs" value="' + v + '"' + (P.blankAs === v ? ' checked' : '') + '> ' + (v === '是' ? '可以抽獎' : '不可以抽獎') + '</label>').join('') + '</div>' : '') +
    '<label class="check"><input type="checkbox" data-opt="header"' + (P.header ? ' checked' : '') + '><span>第一列是欄位名稱，不是人</span></label>' +
    (D.people.length ? '<div class="modes"><label class="rcard"><input type="radio" name="mode" data-opt="mode" value="merge"' + (P.mode === 'merge' ? ' checked' : '') + '><b>加進現在的名單</b><small>新增 ' + (P.good.length - upd) + ' 人、更新 ' + upd + ' 人，其他人不動</small></label>' +
      '<label class="rcard"><input type="radio" name="mode" data-opt="mode" value="replace"' + (P.mode === 'replace' ? ' checked' : '') + '><b>整份換掉</b><small>現在的 ' + D.people.length + ' 人會被這份名單取代，換之前會自動備份</small></label></div>' : '') +
    '</div><div class="table-wrap"><table class="ptable paste"><thead><tr><th>結果</th>' + cols + '</tr></thead><tbody>' + body + '</tbody></table></div>' +
    (list.length > show.length ? '<p class="muted">只列出前 ' + show.length + ' 列，全部共 ' + list.length + ' 列。</p>' : '') +
    '<div class="row-btns"><button type="button" class="btn" data-do="pasteCancel">取消</button><button type="button" class="btn" data-do="pasteAgain">重新貼上</button>' +
    '<button type="button" class="btn primary" data-do="import"' + (need.length || !P.good.length ? ' disabled' : '') + '>匯入 ' + (need.length ? '' : P.good.length + ' 人') + '</button></div>';
}

function takePaste(text) {
  const rows = PASTE.parse(text);
  if (!rows.length) return;
  if (rows[0].length < 3) { dialog({ title: '欄位不夠', text: '貼上的內容只有 ' + rows[0].length + ' 欄。至少要有單位、工號、姓名三欄，請回 Excel 重新選取再複製。' }); $('pasteBox').value = ''; return; }
  const g = PASTE.guess(rows);
  paste = { rows, header: g.header, map: g.map, blankAs: '是', pad: false, mode: 'merge' };
  render();
}

async function importPeople(btn) {
  const P = paste;
  const lines = [];
  if (P.bad.length) lines.push(P.bad.length + ' 列有問題，會跳過：\n' + P.bad.slice(0, 5).map(p => '・' + (p.name || p.id || '第 ' + p.line + ' 列') + '：' + p.errors.join('；')).join('\n') + (P.bad.length > 5 ? '\n・還有 ' + (P.bad.length - 5) + ' 列' : ''));
  const replace = P.mode === 'replace' && D.people.length > 0;
  if (replace) lines.unshift('現在的 ' + D.people.length + ' 人會換成新的 ' + P.good.length + ' 人。');
  if (lines.length && !(await confirmBox(replace ? '確定要整份換掉？' : '確定要匯入？', lines.join('\n\n'), replace ? '換掉名單' : '匯入 ' + P.good.length + ' 人', replace))) return;
  const people = P.good.map(p => ({ county: p.county, dept: p.dept, unit: p.unit, id: p.id, name: p.name, eligible: p.eligible }));
  const r = await act(btn, 'importPeople', { mode: P.mode, people }, 120000);
  if (r && r.code === 'leftover') { needClear(r.message); return; }
  if (!r || !r.ok) return;
  paste = null;
  peopleView = { q: '', page: 0, only: '', rows: null };
  D.people = r.people;
  checked = false;
  render();
  if (r.message.indexOf('\n') >= 0) dialog({ title: '匯入完成', text: r.message }); else toast(r.message);
}

async function needClear(message) {
  if (await dialog({ title: '要先清除彩排資料', text: message, buttons: [{ label: '取消', value: false }, { label: '前往彩排', value: true, primary: true }] })) { paste = null; go('rehearse'); }
}

// ── 3 獎項 ──────────────────────────────────────────

function viewPrizes() {
  if (prizePaste) return viewPrizePaste();
  const eligible = activePeople().filter(p => p.eligible === '是').length;
  const total = prizes.reduce((a, p) => a + (Number(p.qty) || 0), 0);
  const over = eligible && total > eligible;
  return '<h2>獎項</h2><p class="lead">由上往下抽，大獎通常放最後。共 <b id="ptotal">' + total + '</b> 份。</p>' +
    '<p class="note" id="pover"' + (over ? '' : ' hidden') + '>獎項總份數比可以抽獎的人（' + eligible + ' 人）還多，請減少數量或確認名單。</p>' +
    '<div class="prizes">' + prizes.map(prizeCard).join('') + '</div>' +
    '<div class="row-btns"><button type="button" class="btn' + (prizes.length ? '' : ' primary') + '" data-do="prizePaste">從 Excel 貼上獎項</button><button type="button" class="btn add-prize" data-do="addPrize">＋ 新增一個獎項</button></div>';
}

// ── 貼上獎項 ─────────────────────────────────────────

function viewPrizePaste() {
  if (!prizePaste.rows) {
    return '<h2>從 Excel 貼上獎項</h2><ol class="how"><li>在 Excel 選取獎項，連標題那一列一起選，按 Ctrl + C</li><li>點下面的框框，按 Ctrl + V</li></ol>' +
      '<textarea id="prizeBox" rows="8" placeholder="貼在這裡" aria-label="貼上獎項"></textarea>' +
      '<p class="muted">要有獎項名稱、數量兩欄，說明和抽法可以不填，順序不拘。照片匯入後再一個一個放。</p>' +
      '<div class="row-btns"><button type="button" class="btn" data-do="prizePasteCancel">取消</button></div>';
  }
  const P = prizePaste;
  const need = [['name', '獎項名稱'], ['qty', '數量']].filter(f => P.map.indexOf(f[0]) < 0).map(f => f[1]);
  const list = PASTE.checkPrizes(P.rows, P);
  P.good = list.filter(p => !p.errors.length);
  P.bad = list.filter(p => p.errors.length);
  const blanks = list.filter(p => !p.rawMode).length;
  const big = P.good.filter(p => p.qty > 10).length;
  const cols = P.map.map((f, i) => '<th><select data-col="' + i + '" class="' + (f ? '' : 'skip') + '" aria-label="第 ' + (i + 1) + ' 欄是什麼"><option value="">不匯入</option>' +
    PASTE.PRIZE_FIELDS.map(x => '<option value="' + x[0] + '"' + (x[0] === f ? ' selected' : '') + '>' + x[1] + '</option>').join('') + '</select></th>').join('');
  const body = P.bad.concat(P.good).map(p => '<tr class="' + (p.errors.length ? 'bad' : '') + '"><td class="nowrap">' + (p.errors.length ? '<span class="why">' + esc(p.errors.join('；')) + '</span>' : need.length ? '' : '可以匯入') + '</td>' +
    P.map.map((f, i) => '<td class="' + (f ? '' : 'skip') + '">' + esc(P.rows[p.line - 1][i]) + '</td>').join('') + '</tr>').join('');
  return '<h2>確認獎項</h2>' +
    (need.length ? '<p class="note">還不知道哪一欄是「' + need.join('」「') + '」。請在表格最上面一排選好。</p>'
      : '<p class="lead"><b>' + P.good.length + ' 個獎項可以匯入，共 ' + P.good.reduce((a, p) => a + p.qty, 0) + ' 份</b>' + (P.bad.length ? '，<b class="bad-t">' + P.bad.length + ' 列有問題</b>（會跳過，列在最前面）' : '') + '</p>') +
    '<div class="opts">' +
    (big ? '<p class="note">有 ' + big + ' 個獎項超過 10 份，會自動拆成幾組，每組最多 10 份。</p>' : '') +
    (blanks ? '<div class="check"><span>沒寫抽法的 ' + blanks + ' 個獎項，當作：</span>' + MODES.map(m => '<label><input type="radio" name="blankMode" data-opt="blankMode" value="' + m[0] + '"' + (P.blankMode === m[0] ? ' checked' : '') + '> ' + m[0] + '</label>').join('') + '</div>' : '') +
    '<label class="check"><input type="checkbox" data-opt="reverse"' + (P.reverse ? ' checked' : '') + '><span>Excel 最上面是最大獎，匯入時順序倒過來（系統由上往下抽，大獎放最後）</span></label>' +
    '<label class="check"><input type="checkbox" data-opt="header"' + (P.header ? ' checked' : '') + '><span>第一列是欄位名稱，不是獎項</span></label>' +
    (prizes.length ? '<div class="modes"><label class="rcard"><input type="radio" name="mode" data-opt="mode" value="append"' + (P.mode === 'append' ? ' checked' : '') + '><b>加在現在的獎項後面</b><small>現在的 ' + prizes.length + ' 個獎項不動</small></label>' +
      '<label class="rcard"><input type="radio" name="mode" data-opt="mode" value="replace"' + (P.mode === 'replace' ? ' checked' : '') + '><b>整份換掉</b><small>現在的 ' + prizes.length + ' 個獎項會被取代，名稱相同的會保留照片</small></label></div>' : '') +
    '</div><div class="table-wrap"><table class="ptable paste"><thead><tr><th>結果</th>' + cols + '</tr></thead><tbody>' + body + '</tbody></table></div>' +
    '<div class="row-btns"><button type="button" class="btn" data-do="prizePasteCancel">取消</button><button type="button" class="btn" data-do="prizePaste">重新貼上</button>' +
    '<button type="button" class="btn primary" data-do="prizeImport"' + (need.length || !P.good.length ? ' disabled' : '') + '>放進獎項' + (need.length ? '' : '（' + P.good.length + ' 個）') + '</button></div>';
}

function takePrizePaste(text) {
  const rows = PASTE.parse(text);
  if (!rows.length) return;
  if (rows[0].length < 2) { dialog({ title: '欄位不夠', text: '貼上的內容只有 1 欄。至少要有獎項名稱、數量兩欄，請回 Excel 重新選取再複製。' }); $('prizeBox').value = ''; return; }
  const g = PASTE.guessPrizes(rows);
  prizePaste = { rows, header: g.header, map: g.map, blankMode: '一次抽完', reverse: false, mode: 'append' };
  render();
}

// 只放進草稿，按「儲存」才寫進 Sheet
async function importPrizes() {
  const P = prizePaste;
  if (P.bad.length && !(await confirmBox('有 ' + P.bad.length + ' 列會跳過', P.bad.slice(0, 5).map(p => '・' + (p.name || '第 ' + p.line + ' 列') + '：' + p.errors.join('；')).join('\n') + (P.bad.length > 5 ? '\n・還有 ' + (P.bad.length - 5) + ' 列' : ''), '放進 ' + P.good.length + ' 個獎項'))) return;
  const photo = {};
  if (P.mode === 'replace') prizes.forEach(p => { if (p.photo && !photo[p.name]) photo[p.name] = p.photo; });
  const add = [];
  (P.reverse ? P.good.slice().reverse() : P.good).forEach(p => add.push(...splitPrize({ name: p.name, desc: p.desc, qty: p.qty, photo: photo[p.name] || '', mode: p.mode })));
  const next = P.mode === 'replace' ? add : prizes.concat(add);
  if (next.length > MAX_PRIZES) { dialog({ title: '獎項太多', text: '拆組後會有 ' + next.length + ' 個獎項，最多 ' + MAX_PRIZES + ' 個。' }); return; }
  prizes = next;
  prizePaste = null;
  render();
  toast('已放進 ' + add.length + ' 個獎項，看過沒問題再按「儲存」。');
}

function prizeCard(p, i) {
  const img = imageOf(p.photo);
  const err = prizeError(p);
  return '<article class="prize" data-i="' + i + '"><div class="ord"><button type="button" class="mini" data-do="up" aria-label="往前移"' + (i ? '' : ' disabled') + '>▲</button><b>' + (i + 1) + '</b>' +
    '<button type="button" class="mini" data-do="down" aria-label="往後移"' + (i < prizes.length - 1 ? '' : ' disabled') + '>▼</button></div>' +
    '<div class="pic"><div class="thumb"' + (img ? ' data-img="' + esc(img.id) + '"' : '') + '>' + (img ? '' : p.photo ? '找不到照片' : '沒有照片') + '</div>' +
    '<button type="button" class="btn sm" data-do="photo">' + (p.photo ? '換照片' : '放照片') + '</button>' + (p.photo ? '<button type="button" class="btn sm" data-do="noPhoto">拿掉</button>' : '') + '</div>' +
    '<div class="pf"><label class="field"><span>獎項名稱</span><input type="text" data-p="name" maxlength="100" value="' + esc(p.name) + '"></label>' +
    '<label class="field"><span>說明（可以不填，投影時顯示在名稱下面）</span><textarea data-p="desc" rows="1" maxlength="300">' + esc(p.desc) + '</textarea></label>' +
    '<div class="pline"><label class="field qty"><span>數量</span><input type="number" data-p="qty" min="1" step="1" inputmode="numeric" value="' + esc(p.qty || '') + '"></label>' +
    '<div class="field"><span>抽法</span><div class="seg">' + MODES.map(m => '<label title="' + m[1] + '"><input type="radio" name="mode' + i + '" data-p="mode" value="' + m[0] + '"' + (p.mode === m[0] ? ' checked' : '') + '><span>' + m[0] + '</span></label>').join('') + '</div></div>' +
    '<button type="button" class="btn sm danger" data-do="delPrize">刪除</button></div>' +
    '<p class="why" data-err>' + esc(err) + '</p>' + splitButton(p) + '</div></article>';
}

// 一組最多 10 份，超過的拆成幾組
function splitPrize(p) {
  const parts = [];
  for (let left = p.qty; left > 0; left -= 10) parts.push(Object.assign({}, p, { qty: Math.min(10, left) }));
  return parts;
}

const splitButton = p => '<button type="button" class="btn sm" data-do="split"' + (p.qty > 10 && Math.floor(p.qty) === p.qty && p.qty <= 200 ? '' : ' hidden') + '>自動拆成 ' + Math.ceil((p.qty || 0) / 10) + ' 組</button>';

// 打字時只更新提示與總數，不重畫，游標才不會跑掉
function prizeTouched(i) {
  const card = document.querySelector('.prize[data-i="' + i + '"]');
  card.querySelector('[data-err]').textContent = prizeError(prizes[i]);
  card.querySelector('[data-do=split]').outerHTML = splitButton(prizes[i]);
  const total = prizes.reduce((a, p) => a + (Number(p.qty) || 0), 0);
  const eligible = activePeople().filter(p => p.eligible === '是').length;
  $('ptotal').textContent = total;
  $('pover').hidden = !(eligible && total > eligible);
  renderNav();
}

// 儲存前列出改了哪些：先用名稱與說明對應新舊獎項，剩下的依位置
function prizeDiff() {
  const old = D.prizes.map((p, i) => Object.assign({ i }, p));
  const pair = prizes.map(() => null);
  const match = fn => prizes.forEach((p, i) => {
    if (pair[i]) return;
    const k = old.findIndex(o => o && fn(o, p, i));
    if (k >= 0) { pair[i] = old[k]; old[k] = null; }
  });
  match((o, p) => o.name === p.name && o.desc === p.desc && o.qty === p.qty);
  match((o, p) => o.name === p.name);
  match((o, p, i) => o.i === i);
  const out = [];
  prizes.forEach((p, i) => {
    const o = pair[i];
    if (!o) { out.push('新增「' + p.name + '」' + p.qty + ' 份，' + p.mode); return; }
    const c = [];
    if (o.name !== p.name) c.push('名稱改成「' + p.name + '」');
    if (o.desc !== p.desc) c.push('說明有修改');
    if (o.qty !== p.qty) c.push('數量 ' + (o.qty || '空白') + ' → ' + p.qty);
    if (o.mode !== p.mode) c.push('改成' + p.mode);
    if (o.photo !== p.photo) c.push(p.photo ? '換照片' : '拿掉照片');
    if (c.length) out.push('「' + o.name + '」：' + c.join('、'));
  });
  old.filter(Boolean).forEach(o => out.push('刪除「' + o.name + '」'));
  const kept = pair.filter(Boolean).map(o => o.i);
  if (kept.some((v, i) => i && v < kept[i - 1])) out.push('抽獎順序有調整');
  return out;
}

async function savePrizes(btn) {
  const diff = prizeDiff();
  const text = '・' + (diff.length ? diff : ['內容有修改']).slice(0, 15).join('\n・') + (diff.length > 15 ? '\n・還有 ' + (diff.length - 15) + ' 項' : '');
  if (!(await confirmBox('確認這次的修改', text, '儲存'))) return;
  const r = await act(btn, 'prizes', { hash: D.prizeHash, prizes });
  if (r && r.code === 'leftover') { needClear(r.message); return; }
  if (!r || !r.ok) return;
  D.prizes = r.prizes;
  D.prizeHash = r.prizeHash;
  prizes = clone(D.prizes);
  checked = false;
  toast(r.message);
  render();
}

async function prizeAct(btn, what, i) {
  if (what === 'addPrize') prizes.push({ name: '', desc: '', qty: 1, photo: '', mode: '一次抽完' });
  else if (what === 'up' || what === 'down') { const j = i + (what === 'up' ? -1 : 1); [prizes[i], prizes[j]] = [prizes[j], prizes[i]]; }
  else if (what === 'delPrize') {
    if ((prizes[i].name || prizes[i].desc) && !(await confirmBox('刪除「' + (prizes[i].name || '未命名') + '」？', '按「儲存」之後才會真的刪掉。', '刪除', true))) return;
    prizes.splice(i, 1);
  } else if (what === 'split') {
    prizes.splice(i, 1, ...splitPrize(prizes[i]));
  } else if (what === 'noPhoto') prizes[i].photo = '';
  else if (what === 'photo') {
    const p = prizes[i];
    const r = await upload(btn, 'photo', p.name);
    if (!r) return;
    p.photo = r.name;
  }
  render();
  if (what === 'addPrize') { const el = document.querySelector('.prize:last-child input[data-p=name]'); el.focus(); el.scrollIntoView({ block: 'center' }); }
}

// ── 4 畫面圖片 ───────────────────────────────────────

function viewImages() {
  const yes = (k, label) => '<label class="check"><input type="checkbox" data-toggle="' + esc(k) + '"' + (D.settings[k] === '是' ? ' checked' : '') + '><span>' + label + '</span></label>';
  return '<h2>畫面圖片</h2><p class="lead">沒有圖片也可以用，畫面會是純色背景。</p><div class="imgs">' + IMAGES.map(([role, k, label, hint]) => {
    const img = imageOf(D.settings[k]);
    return '<div class="img-card"><div class="thumb wide img-' + role + '"' + (img ? ' data-img="' + esc(img.id) + '"' : '') + '>' + (img ? '' : D.settings[k] ? '還沒放圖片' : '不使用圖片') + (role === 'home' ? '<i>QR code</i>' : '') + '</div>' +
      '<b>' + label + '</b><small>' + hint + '</small><div class="row-btns"><button type="button" class="btn sm" data-do="slot" data-role="' + role + '">' + (img ? '換一張' : '選擇圖片') + '</button>' +
      (D.settings[k] ? '<button type="button" class="btn sm" data-do="slotOff" data-role="' + role + '">' + (img ? '拿掉' : '不使用') + '</button>' : '') + '</div></div>';
  }).join('') + '</div><h3>顯示方式</h3>' +
    yes('前台顯示活動名稱', '投影畫面顯示活動名稱（背景圖已經有標題的話，請取消勾選）') +
    yes('獎項頁與抽獎頁顯示 Logo', '獎項頁和抽獎頁也放 Logo（主頁一定會放）');
}

async function slotAct(btn, what, role) {
  let r;
  if (what === 'slot') r = await upload(btn, role);
  else {
    if (imageOf(D.settings[IMAGES.find(x => x[0] === role)[1]]) && !(await confirmBox('拿掉這張圖？', '投影畫面不會再用它。檔案還留在雲端硬碟的「素材」資料夾。', '拿掉'))) return;
    r = await act(btn, 'clearImage', { role });
  }
  if (!r || !r.ok) return;
  const s = r.settings;
  IMAGES.forEach(x => { D.settings[x[1]] = s[x[1]]; info[x[1]] = s[x[1]]; });
  checked = false;
  render();
}

async function toggleSetting(box) {
  const k = box.dataset.toggle;
  const v = box.checked ? '是' : '否';
  box.disabled = true;
  const r = await act(null, 'settings', { values: { [k]: v } });
  box.disabled = false;
  if (!r || !r.ok) { box.checked = !box.checked; return; }
  D.settings[k] = v;
  info[k] = v;
  toast('已儲存');
}

// ── 5 資料檢查 ───────────────────────────────────────

// 檢查項目要去哪一步修正
function fixStep(item) {
  if (/圖片/.test(item)) return 'images';
  if (/獎/.test(item) && !/資格/.test(item) || /獎項/.test(item)) return 'prizes';
  if (/初始化/.test(item)) return '';
  return 'people';
}

function viewCheck() {
  const rows = D.checks.rows.filter(r => r[0] === '錯誤' || r[0] === '提醒');
  const errs = rows.filter(r => r[0] === '錯誤').length;
  const dirty = ['info', 'prizes'].filter(dirtyOf).map(s => STEPS.find(x => x[0] === s)[1]);
  return '<h2>資料檢查</h2><p class="lead">檢查工號重複、漏填、獎項數量和圖片。每次改完名單或獎項都再按一次。</p>' +
    (dirty.length ? '<p class="note">「' + dirty.join('」「') + '」有修改還沒儲存，檢查的會是儲存前的內容。</p>' : '') +
    '<button type="button" class="btn primary big" data-do="runCheck">開始檢查</button>' +
    (!checked ? '' : !rows.length ? '<p class="all-ok">沒有發現問題，可以繼續下一步。</p>' :
      '<p class="lead"><b>' + (errs ? errs + ' 個錯誤一定要修正' : '沒有錯誤') + '</b>' + (rows.length > errs ? '，' + (rows.length - errs) + ' 個提醒看過就好' : '') + '</p>' +
      '<ul class="found">' + rows.map((r, i) => '<li class="' + (r[0] === '錯誤' ? 'err' : '') + '"><div><b>' + esc(r[1]) + '</b><p>' + esc(r[2]) + '</p></div>' +
        (fixStep(r[1]) ? '<button type="button" class="btn sm" data-do="fix" data-n="' + i + '">去' + (r[0] === '錯誤' ? '修正' : '看看') + '</button>' : '') + '</li>').join('') + '</ul>');
}

async function runCheck(btn) {
  const r = await act(btn, 'check', null, 90000);
  if (!r || !r.ok) return;
  D.checks.rows = r.issues.map(x => [x.level, x.item, x.detail]);
  checked = true;
  render();
}

// 名單的問題：只列出檢查結果提到的列；沒寫列號的用工號找
function gotoFix(n) {
  const r = D.checks.rows.filter(x => x[0] === '錯誤' || x[0] === '提醒')[n];
  const to = fixStep(r[1]);
  if (to === 'prizes') prizePaste = null;
  if (to === 'people') {
    const nums = [];
    (r[2].match(/第 [\d、 ]+ 列/g) || []).forEach(m => m.replace(/\d+/g, d => nums.push(Number(d))));
    const rows = nums.length ? nums : D.people.filter(p => p.id && r[2].indexOf(p.id) >= 0).map(p => p.row);
    peopleView = { q: '', page: 0, only: '', rows: rows.length ? rows : null };
    paste = null;
  }
  go(to);
}

// ── 6 連結與 QR code ─────────────────────────────────

function viewLinks() {
  if (!D.deployed) return '<h2>連結與 QR code</h2><p class="note">系統還沒架好，暫時不能產生連結。請系統管理者在 Sheet 執行「活動前 › 初始化」。</p>';
  if (!links) return '<h2>連結與 QR code</h2><p class="muted">正在讀取連結…</p>';
  const card = (k, title, who, warn) => '<div class="link-card"><b>' + title + '</b><p>' + who + '</p>' + (warn ? '<p class="warn-t">' + warn + '</p>' : '') +
    '<div class="row-btns"><button type="button" class="btn primary" data-do="copy" data-k="' + k + '">複製連結</button><a class="btn" href="' + esc(links[k]) + '" target="_blank" rel="noopener">打開看看</a></div></div>';
  return '<h2>連結與 QR code</h2><div class="qr-card"><img id="qr" alt="報到 QR code"><div><b>員工報到 QR code</b><p>印出來放在入口桌上，員工用手機掃了就能報到。</p>' +
    '<div class="row-btns"><button type="button" class="btn primary" data-do="print">列印海報</button><a class="btn" id="qrDl" download="報到QRcode.png">下載圖片</a><button type="button" class="btn" data-do="copy" data-k="checkin">複製連結</button></div></div></div>' +
    '<div class="links">' + card('stage', '抽獎畫面', '在接投影機的電腦打開，只傳給操作抽獎的人。', '拿到連結的人就能抽獎，不要貼到群組。') +
    card('admin', '後台', '就是這個網頁。傳給一起準備資料，或當天控制報到和流程的人。', '拿到連結的人看得到完整名單，也能清除資料，不要貼到群組。') + '</div>';
}

async function loadLinks() {
  if (!D.deployed || links) { drawQr(); return; }
  try {
    const r = await call('links');
    if (!r.ok) { toast(r.message, true); return; }
    links = r;
    if (step === 'links' || step === 'rehearse') render();
  } catch (err) {
    if (err.message !== 'blocked') toast('連結讀取失敗，請按右上角「重新整理」。', true);
  }
}

function qrPng(text) {
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  const n = qr.getModuleCount();
  const quiet = 4;
  const cell = Math.floor(1024 / (n + quiet * 2));
  const c = document.createElement('canvas');
  c.width = c.height = cell * (n + quiet * 2);
  const g = c.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  g.fillStyle = '#000';
  for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) if (qr.isDark(r, k)) g.fillRect((k + quiet) * cell, (r + quiet) * cell, cell, cell);
  return c.toDataURL('image/png');
}

function drawQr() {
  if (!links || !$('qr')) return;
  const png = qrPng(links.checkin);
  $('qr').src = png;
  $('qrDl').href = png;
}

async function printPoster() {
  $('poster').innerHTML = '<h1>' + esc(D.settings['活動名稱']) + '</h1><p>' + esc(D.settings['副標題']) + '</p><img alt="" src="' + qrPng(links.checkin) + '"><h2>掃 QR code 報到</h2><p>輸入工號，確認是自己的名字就完成</p>';
  await $('poster').querySelector('img').decode();
  window.print();
}

async function copyLink(btn) {
  try { await navigator.clipboard.writeText(links[btn.dataset.k]); toast('已複製，可以貼給對方了'); }
  catch (err) { dialog({ title: '請手動複製', html: '<input type="text" readonly value="' + esc(links[btn.dataset.k]) + '" onfocus="this.select()">' }); }
}

// ── 7 彩排 ──────────────────────────────────────────

const FLOW = ['準備中', '報到中', '已截止', '已鎖定', '抽獎中', '已結束'];

function viewRehearse() {
  const at = FLOW.indexOf(D.state);
  const left = D.leftover;
  const hasLeft = left.checkins || left.winners;
  const row = (on, done, title, text, btns) => '<li class="' + (on ? 'on' : done ? 'done' : '') + '"><div><b>' + title + '</b><p>' + text + '</p></div><div class="row-btns">' + (on || !btns.keep ? btns.html || '' : '') + '</div></li>';
  const b = (a, label, on, cls) => (on ? '<button type="button" class="btn ' + (cls || 'primary') + '" data-do="flow" data-act="' + a + '">' + label + '</button>' : '');
  const fresh = at === 0 && !hasLeft;
  return '<h2>彩排</h2><p class="lead">活動前幾天，照順序走一次。走完一定要按最後的「清除資料」，才能正式開始。</p>' +
    '<p class="note">彩排時報到頁是開著的，請在 QR code 公布給員工之前做。</p>' +
    (D.deployed ? '' : '<p class="note">系統還沒架好，暫時不能彩排。請系統管理者在 Sheet 執行「活動前 › 初始化」。</p>') +
    '<ol class="flow-list">' +
    row(fresh, at > 0, '開始報到', '可以用自己的手機掃 QR code 試一次。', { html: b('start', '開始報到', fresh && D.deployed) }) +
    row(at === 1, at > 1, '讓大家都報到', '一次把可以抽獎的人全部設成已報到，再截止。', { html: b('simulate', '模擬全員報到', at === 1, '') + b('close', '截止報到', at === 1) }) +
    row(at === 2, at > 2, '鎖定名單', '確定抽獎名單，投影畫面會自動載入。', { html: b('lock', '鎖定名單', at === 2) }) +
    row(at === 3 || at === 4, at > 4, '實際抽一輪', '在接投影機的電腦打開抽獎畫面，按鍵盤的 → 開始抽。', { html: (at === 3 || at === 4) && links ? '<a class="btn primary" href="' + esc(links.stage) + '" target="_blank" rel="noopener">打開抽獎畫面</a>' : '' }) +
    row(at >= 3 || (at === 0 && !!hasLeft), false, '清除資料', '清掉報到和抽獎紀錄，回到準備中。名單、獎項、設定都會留著，清除前會自動備份。', { html: b('clear', '清除資料', at > 0 || hasLeft, 'danger') }) +
    '</ol>' + (hasLeft ? '<p class="muted">目前有 ' + left.checkins + ' 筆報到、' + left.winners + ' 筆得獎紀錄。</p>' : '') +
    '<div class="row-btns"><button type="button" class="btn sm" data-do="reload">更新狀態</button></div>';
}

async function flowAct(btn, a) {
  const data = { act: a };
  if (a === 'simulate' && !(await confirmBox('把全部的人設成已報到？', '只有彩排時才用。正式活動當天不要按。', '全部報到'))) return;
  if (a === 'clear') {
    const n = D.leftover;
    const ok = await dialog({
      title: '清除報到和抽獎紀錄？',
      html: '<p>會清掉 ' + n.checkins + ' 筆報到、' + n.winners + ' 筆得獎紀錄，回到「準備中」。清除前會自動備份到雲端硬碟。</p><p><b>如果正式活動已經開始，不要按。</b></p>' +
        '<label class="field"><span>請輸入「確定清除」</span><input type="text" id="fClear" autocomplete="off"></label>',
      buttons: [{ label: '取消', value: false }, { label: '清除資料', value: true, danger: true }],
      validate: () => ($('fClear').value.trim() === '確定清除' ? '' : '請輸入「確定清除」四個字'),
      focus: 'fClear',
    });
    if (!ok) return;
    data.text = '確定清除';
  }
  const r = await act(btn, 'rehearse', data, 120000);
  if (!r) return;
  if (r.code === 'leftover') await dialog({ title: '要先清除之前的資料', text: r.message.split('\n')[0] + '\n請先按「清除資料」，再開始彩排。' });
  else if (r.ok) toast(r.title || '已清除，回到準備中');
  await syncState();
}

// 只更新階段、得獎與檢查結果，還沒儲存的修改留著
async function syncState() {
  try {
    const r = await call('load');
    if (!r.ok) return;
    const keep = { info: infoChanges().length ? info : null, prizes: prizesDirty() ? prizes : null, hash: D.prizeHash, base: D.prizes };
    D = r;
    info = keep.info || clone(D.settings);
    if (keep.prizes) { prizes = keep.prizes; D.prizeHash = keep.hash; D.prizes = keep.base; } else prizes = clone(D.prizes);
    render();
  } catch (err) {
    if (err.message !== 'blocked') toast('狀態沒有更新，請按右上角「重新整理」。', true);
  }
}

// ── 事件 ────────────────────────────────────────────

const VIEWS = { info: viewInfo, people: viewPeople, prizes: viewPrizes, images: viewImages, check: viewCheck, links: viewLinks, rehearse: viewRehearse };
const AFTER = {
  info: drawPreview,
  people: () => { if (paste && !paste.rows) $('pasteBox').focus(); else drawPeople(); },
  prizes: () => { if (prizePaste && !prizePaste.rows && !lockOf('prizes')) $('prizeBox').focus(); },
  links: loadLinks,
  rehearse: loadLinks,
};

function onDo(b) {
  const w = b.dataset.do;
  const card = b.closest('.prize');
  const person = b.dataset.row ? D.people.find(p => p.row === Number(b.dataset.row)) : null;
  if (card || w === 'addPrize') return prizeAct(b, w, card ? Number(card.dataset.i) : -1);
  switch (w) {
    case 'paste': case 'pasteAgain': paste = { rows: null }; return render();
    case 'pasteCancel': paste = null; return render();
    case 'prizePaste': prizePaste = { rows: null }; return render();
    case 'prizePasteCancel': prizePaste = null; return render();
    case 'prizeImport': return importPrizes();
    case 'import': return importPeople(b);
    case 'addPerson': return editPerson(b, null);
    case 'editPerson': return editPerson(b, person);
    case 'remove': return confirmBox('移除 ' + person.name + '？', '他會查不到自己的工號，也不會被抽到。之後可以恢復。', '移除', true)
      .then(async ok => { if (ok) savedPeople(await act(b, 'person', { act: 'remove', row: person.row, oldId: person.id })); });
    case 'restore': return act(b, 'person', { act: 'restore', row: person.row, oldId: person.id }).then(savedPeople);
    case 'allRows': peopleView.rows = null; return drawPeople();
    case 'prev': peopleView.page--; return drawPeople();
    case 'next': peopleView.page++; return drawPeople();
    case 'slot': case 'slotOff': return slotAct(b, w, b.dataset.role);
    case 'runCheck': return runCheck(b);
    case 'fix': return gotoFix(Number(b.dataset.n));
    case 'copy': return copyLink(b);
    case 'print': return printPoster();
    case 'flow': return flowAct(b, b.dataset.act);
    case 'reload': return syncState();
    default: return undefined;
  }
}

function onInput(e) {
  const t = e.target;
  if (t.dataset.info) { info[t.dataset.info] = t.value; drawPreview(); renderNav(); return; }
  if (t.dataset.p) {
    const i = Number(t.closest('.prize').dataset.i);
    prizes[i][t.dataset.p] = t.dataset.p === 'qty' ? Number(t.value) || 0 : t.value;
    prizeTouched(i);
    return;
  }
  if (t.id === 'pq') { peopleView.q = t.value; peopleView.page = 0; drawPeople(); }
  if (t.id === 'pasteBox') takePaste(t.value);
  if (t.id === 'prizeBox') takePrizePaste(t.value);
}

function onChange(e) {
  const t = e.target;
  if (t.id === 'ponly') { peopleView.only = t.value; peopleView.page = 0; drawPeople(); return; }
  if (t.dataset.toggle) { toggleSetting(t); return; }
  const P = step === 'prizes' ? prizePaste : paste;
  if (t.dataset.col) {
    P.map = P.map.map(f => (f === t.value ? '' : f));
    P.map[Number(t.dataset.col)] = t.value;
    render();
  } else if (t.dataset.opt) {
    P[t.dataset.opt] = t.type === 'checkbox' ? t.checked : t.value;
    render();
  }
}

function bind() {
  document.addEventListener('click', e => {
    const g = e.target.closest('[data-go]');
    if (g) { go(g.dataset.go); return; }
    const b = e.target.closest('button[data-do]');
    if (b && !busy) onDo(b);
  });
  $('view').addEventListener('input', onInput);
  $('view').addEventListener('change', onChange);
  $('saveBtn').onclick = e => (step === 'info' ? saveInfo : savePrizes)(e.currentTarget);
  $('saveUndo').onclick = async () => {
    if (!(await confirmBox('放棄這一頁的修改？', '會回到上次儲存的內容。', '放棄修改', true))) return;
    if (step === 'info') info = clone(D.settings); else prizes = clone(D.prizes);
    render();
  };
  $('reload').onclick = async () => {
    if ((dirtyOf('info') || dirtyOf('prizes')) && !(await confirmBox('重新整理？', '還沒儲存的修改會不見。', '重新整理', true))) return;
    load();
  };
  $('who').onclick = () => askName(false);
  window.addEventListener('beforeunload', e => { if (D && (dirtyOf('info') || dirtyOf('prizes'))) e.preventDefault(); });
}

async function start() {
  if (!/^[\w-]{20,}$/.test(deployId) || !/^\w{16,}$/.test(key)) {
    block('連結不完整。請向系統管理者索取完整的後台連結。');
    return;
  }
  bind();
  const loading = load();
  if (!localStorage.getItem(WHO_KEY)) await askName(true);
  $('who').textContent = '操作者：' + localStorage.getItem(WHO_KEY);
  await loading;
}

start();
})();
