// 解析從 Excel 或試算表貼上的名單：拆欄、猜欄位、逐列檢查。只做計算，不碰畫面。
const PASTE = (() => {
'use strict';

const FIELDS = [['unit', '單位'], ['id', '工號'], ['name', '姓名'], ['eligible', '可否摸彩'], ['county', '縣市'], ['dept', '部門']];
const HEAD = [
  ['eligible', /摸彩|抽獎|資格/], ['id', /工號|員編|編號/], ['name', /姓名|名字/],
  ['county', /縣市/], ['dept', /部門|處室/], ['unit', /單位|中心|組別/],
];

function normId(s) {
  return String(s || '')
    .replace(/[！-～]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[\s　]/g, '')
    .toUpperCase();
}

// Excel 複製出來是 Tab 分隔；格子裡有換行時會用雙引號包起來
function parse(text) {
  const src = String(text || '').replace(/\r\n?/g, '\n');
  const sep = src.indexOf('\t') >= 0 ? '\t' : ',';
  const rows = [];
  let row = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (quoted) {
      if (c === '"' && src[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"' && cell === '') quoted = true;
    else if (c === sep) { row.push(cell); cell = ''; }
    else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += c;
  }
  row.push(cell);
  rows.push(row);
  const out = rows.map(r => r.map(v => v.replace(/\s+/g, ' ').trim())).filter(r => r.some(v => v));
  const width = out.reduce((a, r) => Math.max(a, r.length), 0);
  return out.map(r => r.concat(Array(width - r.length).fill('')));
}

// 回傳 { header, map }；map 是每一欄對應的欄位，沒有對應的是空字串
function guess(rows) {
  const width = rows.length ? rows[0].length : 0;
  const map = Array(width).fill('');
  const used = {};
  const take = (i, f) => { if (i >= 0 && !map[i] && !used[f]) { map[i] = f; used[f] = true; } };
  (rows[0] || []).forEach((v, i) => {
    const hit = HEAD.find(h => h[1].test(v) && !used[h[0]]);
    if (hit) take(i, hit[0]);
  });
  if (Object.keys(used).length >= 2) return { header: true, map };

  map.fill('');
  Object.keys(used).forEach(k => delete used[k]);
  const col = i => rows.map(r => r[i]).filter(Boolean);
  const share = (i, re) => { const c = col(i); return c.length ? c.filter(v => re.test(v)).length / c.length : 0; };
  const uniq = i => { const c = col(i); return c.length ? new Set(c).size / c.length : 0; };
  const cols = map.map((_, i) => i);
  const best = (re, score) => cols.filter(i => !map[i] && share(i, re) >= 0.8).sort((a, b) => score(b) - score(a))[0];
  const pick = (f, i) => { if (i != null) take(i, f); };
  pick('eligible', best(/^[是否YN可VO]$/i, i => -i));
  pick('id', best(/^[A-Za-z]{0,3}[-\d]{2,}$/, uniq));
  pick('county', best(/^.{2}[縣市]$/, i => -i));
  pick('name', best(/^[\p{Script=Han}·‧・○]{2,5}$/u, uniq));
  pick('unit', cols.filter(i => !map[i] && col(i).length).sort((a, b) => b - a)[0]);
  pick('dept', cols.filter(i => !map[i] && col(i).length).sort((a, b) => b - a)[0]);
  return { header: false, map };
}

function eligibleOf(v, blankAs) {
  const s = normId(v);
  if (!s) return blankAs;
  if (/^(是|Y|YES|V|O|可|可以|1|TRUE|有)$/.test(s)) return '是';
  if (/^(否|N|NO|X|不可|不可以|0|FALSE|無|沒有)$/.test(s)) return '否';
  return '';
}

// 數字工號多數的長度，以及比它短的筆數
function shortIds(ids) {
  const nums = ids.filter(x => /^\d+$/.test(x));
  const count = {};
  nums.forEach(x => { count[x.length] = (count[x.length] || 0) + 1; });
  const len = Number(Object.keys(count).sort((a, b) => count[b] - count[a] || b - a)[0] || 0);
  return { len, n: nums.filter(x => x.length < len).length };
}

// opts：header、map、blankAs、pad（補 0 到幾碼，0＝不補）、existing（工號 → 人）
function check(rows, opts) {
  const at = {};
  opts.map.forEach((f, i) => { if (f) at[f] = i; });
  const get = (r, f) => (f in at ? r[at[f]] : '');
  const people = rows.slice(opts.header ? 1 : 0).map((r, i) => {
    let id = normId(get(r, 'id'));
    if (opts.pad && /^\d+$/.test(id)) id = id.padStart(opts.pad, '0');
    const raw = get(r, 'eligible');
    return {
      line: i + 1 + (opts.header ? 1 : 0), county: get(r, 'county'), dept: get(r, 'dept'), unit: get(r, 'unit'),
      id, name: get(r, 'name'), eligible: eligibleOf(raw, opts.blankAs), raw, errors: [],
    };
  });
  const first = {};
  people.forEach(p => {
    const miss = [['unit', '單位'], ['id', '工號'], ['name', '姓名']].filter(f => !p[f[0]]).map(f => f[1]);
    if (miss.length) p.errors.push('沒有' + miss.join('、'));
    if (!p.eligible) p.errors.push('可否摸彩看不懂「' + p.raw + '」');
    if ([p.county, p.dept, p.unit, p.id, p.name].some(v => /^[=＝]/.test(v))) p.errors.push('內容用等號開頭');
    if (p.id && first[p.id]) p.errors.push('工號跟第 ' + first[p.id] + ' 列重複');
    else if (p.id) first[p.id] = p.line;
    p.exists = !!(p.id && opts.existing && opts.existing[p.id]);
  });
  return people;
}

return { FIELDS, normId, parse, guess, check, shortIds };
})();
if (typeof module !== 'undefined') module.exports = PASTE;
