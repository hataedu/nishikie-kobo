/**
 * 錦絵工房 江戸の文化（スプレッドシート連携版）
 * スプレッドシートの「拡張機能 → Apps Script」に貼り付けて使います。
 * 生徒の照合は「学年・クラス・出席番号」の3つだけで行い、ニックネームは使いません。
 */
const TITLE = '錦絵工房 江戸の文化';
const SH = { status: '学習状況', log: '学習ログ', conf: '設定', save: 'セーブデータ' };
const CULTURES = ['桃山', '寛永', '元禄', '宝暦・天明', '化政'];
const SORTS = ['文学', '絵画', '建築・工芸', '芸能', '儒学・思想', '国学・洋学・科学', '総合'];            // 仕分け
const MATCHES = ['文学', '絵画', '建築・工芸', '芸能', '儒学・思想', '国学・洋学・科学', '塾・学校', '総合']; // 組み合わせ
const STATUS_HEAD = ['照合キー', '学年', 'クラス', '出席番号', 'ニックネーム', '最終学習', 'ログイン回数', '学習時間(分)', '覚えた語(全176)']
  .concat(CULTURES.map(function (x) { return x + 'の進み(全6)'; }),
    CULTURES.map(function (x) { return x + '入試(6点満点)'; }),
    SORTS.map(function (x) { return '仕分け ' + x + '(10点満点)'; }),
    MATCHES.map(function (x) { return '組み合わせ ' + x + '(10点満点)'; }),
    ['苦手な語'], CULTURES.map(function (x) { return '論述 ' + x; }));
const LOG_HEAD = ['日時', '学年', 'クラス', '出席番号', 'ニックネーム', 'できごと', '内容', '結果'];

/* ---------- 学習画面 ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- スプレッドシートのメニュー ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('錦絵工房')
    .addItem('① 初期設定(シートを準備)', 'setup')
    .addSeparator()
    .addItem('選んだ行の生徒の記録を削除', 'deleteStudent')
    .addToUi();
}

/** 必要なシートを作る。何度実行しても、今ある記録は消えない。 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  makeSheet_(ss, SH.status, STATUS_HEAD, ['A:A', 'C:C', 'E:E', 'AI:AN'], 5);
  makeSheet_(ss, SH.log, LOG_HEAD, ['C:C', 'E:H'], 0);
  makeSheet_(ss, SH.save, ['照合キー', '保存番号', 'データ(さわらないでください)', '更新'], ['A:A', 'C:C'], 0);
  if (!ss.getSheetByName(SH.conf)) {
    const s = makeSheet_(ss, SH.conf, ['学年', 'クラス', '出席番号の上限'], ['B:B'], 0);
    const rows = [];
    for (let i = 0; i < 8; i++) rows.push([i < 3 ? i + 1 : '', String(i + 1), i === 0 ? 45 : '']);
    s.getRange(2, 1, rows.length, 3).setValues(rows);
    s.getRange('E1').setValue('A列・B列を書きかえると、ログイン画面の選択肢が変わります。クラスは「1」「A」「特進」など自由に決められます。');
  }
  ss.getSheetByName(SH.status).getRange('F:F').setNumberFormat('yyyy/mm/dd hh:mm');
  ss.getSheetByName(SH.log).getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  ss.getSheetByName(SH.save).hideSheet();
  ss.toast('シートの準備ができました。「設定」シートのクラス名を確認してください。', '錦絵工房', 8);
}

function makeSheet_(ss, name, head, textCols, frozenCols) {
  let s = ss.getSheetByName(name);
  if (s) return s;
  s = ss.insertSheet(name);
  textCols.forEach(function (a) { s.getRange(a).setNumberFormat('@'); });
  s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#f4c3a4');
  s.setFrozenRows(1);
  if (frozenCols) s.setFrozenColumns(frozenCols);
  return s;
}

/** 「学習状況」で選んだ1人分を削除する(番号をまちがえて入った記録の整理用)。学習ログは残す。 */
function deleteStudent() {
  const ui = SpreadsheetApp.getUi(), s = SpreadsheetApp.getActiveSheet(), r = s.getActiveRange().getRow();
  if (s.getName() !== SH.status || r < 2) { ui.alert('「学習状況」シートで、削除したい生徒の行を選んでから実行してください。'); return; }
  const v = s.getRange(r, 1, 1, 5).getDisplayValues()[0], key = v[0];
  if (!key) { ui.alert('空の行です。生徒の行を選んでください。'); return; }
  const a = ui.alert('記録の削除', v[1] + '年 ' + v[2] + ' ' + v[3] + '番(' + v[4] + ')の学習記録を削除します。元にもどせません。よろしいですか？', ui.ButtonSet.OK_CANCEL);
  if (a !== ui.Button.OK) return;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const save = sheet_(SH.save), n = findRow_(save, key), m = findRow_(s, key);
    if (n) save.deleteRow(n);
    if (m) s.deleteRow(m);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}

/* ---------- 学習画面から呼ばれる処理 ---------- */
/** ログイン画面の選択肢 */
function getConfig() { return JSON.stringify(config_()); }

/** ログイン。照合は学年・クラス・出席番号だけ。前回とニックネームが違うときは、本人か確認する。 */
function login(json) {
  const p = JSON.parse(json), id = checkId_(p), nick = text_(p.nick, 20).trim();
  if (!nick) throw new Error('ニックネームを入力してください。');
  const st = sheet_(SH.status), row = findRow_(st, id.key);
  const prev = row ? String(st.getRange(row, 5).getDisplayValue()) : '';
  if (prev && prev !== nick && !p.ok) return JSON.stringify({ ask: prev });
  const r = ensureRow_(st, id.key, [id.key, id.g, id.c, id.n, safe_(nick), new Date(), 0, 0, 0]);
  st.getRange(r, 5, 1, 3).setValues([[safe_(nick), new Date(), (Number(st.getRange(r, 7).getValue()) || 0) + 1]]);
  const sv = sheet_(SH.save), q = findRow_(sv, id.key), d = q ? sv.getRange(q, 2, 1, 2).getValues()[0] : [0, ''];
  addLog_(id, nick, [{ t: Date.now(), e: 'ログイン', c: '', r: '' }]);
  return JSON.stringify({ rev: Number(d[0]) || 0, state: d[1] ? JSON.parse(d[1]) : null });
}

/** 学習の記録を保存する */
function saveProgress(json) {
  const p = JSON.parse(json), id = checkId_(p), nick = text_(p.nick, 20).trim();
  const data = JSON.stringify(p.state);
  if (data.length > 45000) throw new Error('保存データが大きすぎます。');
  const sv = sheet_(SH.save);
  const q = ensureRow_(sv, id.key, [id.key, 0, '', new Date()]);
  const cur = sv.getRange(q, 2, 1, 2).getValues()[0], rev = Number(cur[0]) || 0;
  // 別の端末で先に学習が進んでいたら、上書きせずに両方をまとめてもらう
  if (rev > p.rev && cur[1] && cur[1] !== data) return JSON.stringify({ conflict: JSON.parse(cur[1]), rev: rev });
  sv.getRange(q, 2, 1, 3).setValues([[rev + 1, data, new Date()]]);

  const m = p.sum, num = function (x) { return x === null || x === undefined ? '' : Number(x) || 0; };
  const st = sheet_(SH.status);
  const r = ensureRow_(st, id.key, [id.key, id.g, id.c, id.n, safe_(nick), new Date(), 1, 0, 0]);
  st.getRange(r, 6).setValue(new Date());
  st.getRange(r, 8, 1, 33).setValues([[num(m.min), num(m.words)]
    .concat(five_(m.steps).map(num), five_(m.exam).map(num), list_(m.dojo, 15).map(num), [safe_(text_(m.weak, 300))], five_(m.text).map(function (x) { return safe_(text_(x, 1000)); }))]);

  // 通信のやり直しで、同じログが二重に残らないようにする
  const cache = CacheService.getScriptCache(), bid = 'b_' + text_(p.bid, 60);
  if (p.ev && p.ev.length && !cache.get(bid)) { addLog_(id, nick, p.ev.slice(0, 50)); cache.put(bid, '1', 21600); }
  return JSON.stringify({ rev: rev + 1 });
}

/* ---------- 部品 ---------- */
function sheet_(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error('「' + name + '」シートがありません。先生に、メニューの「初期設定」を実行してもらってください。');
  return s;
}
function config_() {
  const s = sheet_(SH.conf), n = Math.max(1, s.getLastRow() - 1), v = s.getRange(2, 1, n, 3).getDisplayValues();
  const col = function (i) { return v.map(function (r) { return r[i].trim(); }).filter(String); };
  return { g: col(0), c: col(1), max: Number(col(2)[0]) || 45 };
}
function checkId_(p) {
  const f = config_(), g = String(p.g), c = String(p.c), n = Number(p.n);
  if (f.g.indexOf(g) < 0 || f.c.indexOf(c) < 0 || !(n >= 1 && n <= f.max && n % 1 === 0)) throw new Error('学年・クラス・出席番号を確かめてください。');
  return { g: g, c: c, n: n, key: g + '_' + c + '_' + n };
}
function findRow_(s, key) {
  const n = s.getLastRow() - 1;
  if (n < 1) return 0;
  const i = s.getRange(2, 1, n, 1).getDisplayValues().findIndex(function (r) { return r[0] === key; });
  return i < 0 ? 0 : i + 2;
}
function ensureRow_(s, key, values) {
  const r = findRow_(s, key);
  if (r) return r;
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const again = findRow_(s, key);
    if (again) return again;
    const n = s.getLastRow() + 1;
    if (n > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
    s.getRange(n, 1, 1, values.length).setValues([values]);
    SpreadsheetApp.flush();
    return n;
  } finally { lock.releaseLock(); }
}
function addLog_(id, nick, ev) {
  const s = sheet_(SH.log), now = Date.now();
  ev.forEach(function (x) {
    const t = Math.abs(now - x.t) < 86400000 * 7 ? x.t : now;
    s.appendRow([new Date(t), id.g, id.c, id.n, safe_(nick), safe_(text_(x.e, 40)), safe_(text_(x.c, 100)), safe_(text_(x.r, 1000))]);
  });
}
function text_(x, n) { return String(x === null || x === undefined ? '' : x).slice(0, n); }
function list_(a, n) { const r = Array.isArray(a) ? a.slice(0, n) : []; while (r.length < n) r.push(''); return r; }
function five_(a) { return list_(a, 5); }
/** 「=」などで始まる入力が、数式として動かないようにする */
function safe_(s) { return /^[=+\-@']/.test(s) ? "'" + s : s; }
