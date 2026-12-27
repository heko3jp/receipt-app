/**
 * 勤怠アプリ（Google スプレッドシート + Apps Script）
 *
 * 末尾が _ の関数はブラウザから呼び出せません。ブラウザから呼べるのは api / doGet と、
 * スプレッドシートのメニュー用の関数（画面がない場所では必ず失敗する）だけです。
 */

var TZ = 'Asia/Tokyo';
var OPEN_LIMIT = 16 * 60;      // 出勤から16時間を過ぎた退勤なしの記録は「退勤漏れ」とみなす
var DAY_LEGAL = 8 * 60;        // 法定労働時間（日）
var WEEK_LEGAL = 40 * 60;      // 法定労働時間（週。日曜はじまり）
var OT_60H = 60 * 60;          // 月60時間超の割増の境目
var KINDS = { '有給': 1, '有給(半日)': 0.5, '特別休暇': 1, '欠勤': 1 };

var TABLES = {
  emp: { sheet: '従業員', cols: ['id', 'name', 'type', 'wage', 'allowance', 'schedMin', 'hire', 'active', 'pinHash', 'token'],
    head: ['ID', '氏名', '区分', '時給/月給', '手当(月額)', '所定労働(分/日)', '入社日', '在籍', '暗証番号(変換済)', '個人リンク用キー'] },
  rec: { sheet: '勤務記録', cols: ['id', 'empId', 'date', 'in', 'out', 'breaks', 'note', 'source', 'updated'],
    head: ['ID', '従業員ID', '勤務日', '出勤', '退勤', '休憩', 'メモ', '打刻元', '更新日時'] },
  leave: { sheet: '休暇', cols: ['id', 'empId', 'date', 'kind', 'status', 'note', 'updated'],
    head: ['ID', '従業員ID', '日付', '種類', '状態', 'メモ', '更新日時'] },
  grant: { sheet: '有給付与', cols: ['id', 'empId', 'date', 'days'], head: ['ID', '従業員ID', '付与日', '日数'] },
  conf: { sheet: '設定', cols: ['id', 'value'], head: ['項目', '値'] },
  log: { sheet: '操作ログ', cols: ['id', 'at', 'by', 'empId', 'action', 'detail'], head: ['ID', '日時', '操作者', '従業員ID', '操作', '内容'] }
};

var DEFAULTS = {
  company: 'セノキモータース', closingDay: '25', offDays: '0', legalDay: '0', holidayOff: '1', extraOff: '',
  autoBreak: '0', monthHours: '173', rateOt: '1.25', rateOt60: '1.5', rateHoliday: '1.35', rateNight: '0.25'
};

/* ───────── 入口 ───────── */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('勤怠')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** ブラウザからの呼び出しはすべてここを通る。 */
function api(req) {
  try {
    req = req || {};
    var name = String(req.action || '');
    if (!Object.prototype.hasOwnProperty.call(ACTIONS, name)) fail_('不明な操作です');
    var a = ACTIONS[name];
    CACHE = {};
    var run = function () {
      var who = auth_(req, a.roles);
      return { ok: true, data: a.run(req.args || {}, who) };
    };
    if (!a.write) return run();
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) fail_('混み合っています。もう一度お試しください');
    try {
      var out = run();
      SpreadsheetApp.flush();
      return out;
    } finally { lock.releaseLock(); }
  } catch (e) {
    if (e && e.userMessage) return { ok: false, error: e.userMessage, code: e.code || '' };
    console.error(e && e.stack || e);
    return { ok: false, error: 'エラーが発生しました。時間をおいてもう一度お試しください', code: '' };
  }
}

function fail_(msg, code) {
  var e = new Error(msg);
  e.userMessage = msg; e.code = code;
  throw e;
}

/* ───────── スプレッドシートのメニュー ───────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('勤怠')
    .addItem('① 初期設定', 'menuSetup')
    .addItem('② アプリのURLを登録', 'menuUrl')
    .addItem('③ リンクを表示', 'menuLinks')
    .addSeparator()
    .addItem('管理者パスワードを変更', 'menuPassword')
    .addItem('店舗端末・管理者のリンクを作り直す', 'menuReissue')
    .addToUi();
}

function menuSetup() {
  var ui = SpreadsheetApp.getUi();
  setup_();
  if (!prop_('adminHash')) askPassword_(ui);
  ui.alert('初期設定が終わりました。次に「デプロイ」をして、② でURLを登録してください。');
}

function menuUrl() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('アプリのURL', 'デプロイで表示された https://script.google.com/…/exec を貼り付けてください', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var url = r.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/\S+\/exec$/.test(url)) { ui.alert('/exec で終わるURLを貼り付けてください。'); return; }
  setProp_('url', url);
  menuLinks();
}

function menuLinks() {
  var ui = SpreadsheetApp.getUi();
  if (!prop_('url')) { ui.alert('先に ② でURLを登録してください。'); return; }
  ui.alert('店舗端末用:\n' + link_(prop_('kioskToken')) + '\n\n管理者用（人に教えないでください）:\n' + link_(prop_('adminToken')) +
    '\n\n従業員のスマホ用リンクは、管理者画面の「従業員」で確認できます。');
}

function menuPassword() { askPassword_(SpreadsheetApp.getUi()); }

function menuReissue() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('今の店舗端末用・管理者用リンクは使えなくなります。作り直しますか？', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  setProp_('kioskToken', token_()); setProp_('adminToken', token_());
  menuLinks();
}

function askPassword_(ui) {
  var r = ui.prompt('管理者パスワード', '8文字以上で決めてください', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var pw = r.getResponseText();
  if (pw.length < 8) { ui.alert('8文字以上にしてください。'); return askPassword_(ui); }
  setProp_('adminHash', hash_('admin', pw));
  setProp_('session', token_()); // ログイン中の画面をすべて無効にする
  ui.alert('管理者パスワードを設定しました。');
}

function setup_() {
  CACHE = {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(function (t) {
    var d = TABLES[t];
    if (ss.getSheetByName(d.sheet)) return;
    var sh = ss.insertSheet(d.sheet);
    sh.getRange(1, 1, 1, d.head.length).setNumberFormat('@').setValues([d.head]);
    sh.setFrozenRows(1);
  });
  var have = rows_('conf').map(function (r) { return r.id; });
  Object.keys(DEFAULTS).forEach(function (k) { if (have.indexOf(k) < 0) add_('conf', { id: k, value: DEFAULTS[k] }); });
  ['salt', 'kioskToken', 'adminToken', 'session'].forEach(function (k) { if (!prop_(k)) setProp_(k, token_()); });
}

/* ───────── 保存 ───────── */

var CACHE = {};

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }
function token_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); }
function id_() { return 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 11); }
function link_(t) { return (prop_('url') || '') + '?k=' + t; }
function hash_(who, s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, prop_('salt') + '|' + who + '|' + s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ((x + 256) % 256 + 256).toString(16).slice(1); }).join('');
}

function sheet_(t) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABLES[t].sheet);
  if (!sh) fail_('初期設定がまだです。スプレッドシートの「勤怠」メニューから行ってください');
  return sh;
}

function rows_(t) {
  if (CACHE[t]) return CACHE[t];
  var sh = sheet_(t), cols = TABLES[t].cols, n = sh.getLastRow() - 1;
  var vals = n > 0 ? sh.getRange(2, 1, n, cols.length).getDisplayValues() : [];
  return CACHE[t] = vals.map(function (v, i) {
    var o = { _row: i + 2 };
    cols.forEach(function (c, j) { o[c] = v[j]; });
    return o;
  }).filter(function (o) { return o.id; });
}

// 「=」などで始まる入力が数式として実行されないよう、文字列として書き込む
function cell_(v) { v = v == null ? '' : String(v); return /^[=+\-@']/.test(v) ? "'" + v : v; }

function put_(t, row, o) {
  var cols = TABLES[t].cols, sh = sheet_(t);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
  sh.getRange(row, 1, 1, cols.length).setNumberFormat('@').setValues([cols.map(function (c) { return cell_(o[c]); })]);
  delete CACHE[t];
}
function add_(t, o) { if (!o.id) o.id = id_(); put_(t, sheet_(t).getLastRow() + 1, o); return o; }
function set_(t, o, patch) { Object.keys(patch).forEach(function (k) { o[k] = patch[k]; }); put_(t, o._row, o); return o; }
function del_(t, o) { sheet_(t).deleteRow(o._row); delete CACHE[t]; }
function find_(t, id) { return rows_(t).filter(function (r) { return r.id === id; })[0]; }
function log_(by, empId, action, detail) { add_('log', { at: stamp_(), by: by, empId: empId, action: action, detail: detail || '' }); }

function conf_() {
  var c = {};
  Object.keys(DEFAULTS).forEach(function (k) { c[k] = DEFAULTS[k]; });
  rows_('conf').forEach(function (r) { c[r.id] = r.value; });
  var out = { company: c.company, offDays: split_(c.offDays).map(Number), extraOff: split_(c.extraOff), holidayOff: c.holidayOff === '1', legalDay: c.legalDay === '' ? -1 : Number(c.legalDay) };
  ['closingDay', 'autoBreak', 'monthHours', 'rateOt', 'rateOt60', 'rateHoliday', 'rateNight'].forEach(function (k) { out[k] = Number(c[k]); });
  return out;
}
function split_(s) { return String(s || '').split(/[\s,、]+/).filter(String); }

/* ───────── 日付と時刻 ───────── */

function now_() {
  var s = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  return { date: s.slice(0, 10), min: toMin_(s.slice(11)) };
}
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function dayNo_(d) { var p = d.split('-'); return Math.round(Date.UTC(+p[0], p[1] - 1, +p[2]) / 864e5); }
function fromNo_(n) { return new Date(n * 864e5).toISOString().slice(0, 10); }
function addDays_(d, n) { return fromNo_(dayNo_(d) + n); }
function dow_(d) { return (dayNo_(d) + 4) % 7; }
function addMonths_(d, m) {
  var p = d.split('-').map(Number), t = p[0] * 12 + p[1] - 1 + m, y = Math.floor(t / 12), mo = t % 12;
  var last = new Date(Date.UTC(y, mo + 1, 0)).getUTCDate();
  return new Date(Date.UTC(y, mo, Math.min(p[2], last))).toISOString().slice(0, 10);
}
function isDate_(d) { return /^\d{4}-\d\d-\d\d$/.test(d) && !isNaN(dayNo_(d)) && fromNo_(dayNo_(d)) === d; }
function toMin_(s) { var p = String(s).split(':'); return p[0] * 60 + +p[1]; }
function hhmm_(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + m % 60).slice(-2); }

/** 締め日から「○月分」の期間を出す。closing が 0 なら月末締め。 */
function period_(ym, closing) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(ym)) fail_('月の指定が正しくありません');
  var first = ym + '-01';
  if (!closing) return { ym: ym, from: first, to: addDays_(addMonths_(first, 1), -1) };
  return { ym: ym, from: addDays_(addDays_(addMonths_(first, -1), closing - 1), 1), to: addDays_(first, closing - 1) };
}
function currentYm_(date, closing) {
  return (closing && +date.slice(8) > closing ? addMonths_(date.slice(0, 7) + '-01', 1) : date).slice(0, 7);
}

/** 入力された時刻を分にする。base より前なら翌日の時刻とみなす。 */
function parseTime_(s, base) {
  var t = String(s).trim().replace(/[０-９：]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); });
  var m = /^(\d{1,2}):?(\d{2})$/.exec(t);
  if (!m || +m[2] > 59 || +m[1] > 47) fail_('時刻は 9:00 のように入力してください');
  var v = m[1] * 60 + +m[2];
  return base != null && v < base && v < 1440 ? v + 1440 : v;
}
function breaks_(s) {
  return split_(s).map(function (x) {
    var p = x.split('-');
    return [toMin_(p[0]), p[1] ? toMin_(p[1]) : null];
  });
}
function breakStr_(list) { return list.map(function (b) { return hhmm_(b[0]) + '-' + (b[1] == null ? '' : hhmm_(b[1])); }).join(' '); }

/* ───────── 集計 ───────── */

var HOLIDAYS = {};
/** 祝日の名前（祝日でなければ空）。2023年以降の祝日法どおり。春分・秋分は計算による見込みで、2099年まで。 */
function holiday_(d) {
  var y = +d.slice(0, 4);
  if (y < 2023 || y > 2099) return '';
  if (!HOLIDAYS[y]) HOLIDAYS[y] = holidays_(y);
  return HOLIDAYS[y][d] || '';
}
function holidays_(y) {
  var h = {}, day = function (m, n) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + n).slice(-2); };
  var monday = function (m, nth) { return day(m, 1 + (8 - dow_(day(m, 1))) % 7 + (nth - 1) * 7); };
  var equinox = function (base) { return Math.floor(base + 0.242194 * (y - 1980) - Math.floor((y - 1980) / 4)); };
  h[day(1, 1)] = '元日'; h[monday(1, 2)] = '成人の日'; h[day(2, 11)] = '建国記念の日'; h[day(2, 23)] = '天皇誕生日';
  h[day(3, equinox(20.8431))] = '春分の日'; h[day(4, 29)] = '昭和の日'; h[day(5, 3)] = '憲法記念日'; h[day(5, 4)] = 'みどりの日';
  h[day(5, 5)] = 'こどもの日'; h[monday(7, 3)] = '海の日'; h[day(8, 11)] = '山の日'; h[monday(9, 3)] = '敬老の日';
  h[day(9, equinox(23.2488))] = '秋分の日'; h[monday(10, 2)] = 'スポーツの日'; h[day(11, 3)] = '文化の日'; h[day(11, 23)] = '勤労感謝の日';
  var base = Object.keys(h).sort(), add = {};
  base.forEach(function (d) {
    var n = addDays_(d, 1);
    if (dow_(d) === 0) { while (h[n]) n = addDays_(n, 1); add[n] = '振替休日'; }
    else if (!h[n] && h[addDays_(d, 2)] && dow_(n) !== 0) add[n] = '国民の休日';
  });
  Object.keys(add).forEach(function (d) { h[d] = add[d]; });
  return h;
}

function isOff_(d, cf) { return (cf.holidayOff && !!holiday_(d)) || cf.offDays.indexOf(dow_(d)) >= 0 || dow_(d) === cf.legalDay || cf.extraOff.indexOf(d) >= 0; }

/** 1勤務の「働いた分」を1分ずつ並べて返す（退勤前なら null）。 */
function minutes_(rec, cf) {
  if (!rec || !rec.in || !rec.out) return null;
  var s = toMin_(rec.in), e = toMin_(rec.out), br = breaks_(rec.breaks);
  if (!br.length && cf.autoBreak && e - s > 360) {
    var b = s <= 720 && e >= 720 + cf.autoBreak ? 720 : s + Math.floor((e - s - cf.autoBreak) / 2);
    br = [[b, b + cf.autoBreak]];
  }
  var out = [];
  for (var m = s; m < e; m++) {
    if (!br.some(function (x) { return m >= x[0] && m < (x[1] == null ? e : x[1]); })) out.push(m);
  }
  return out;
}

/**
 * 期間の集計。1分単位で、端数の切り捨てはしない。
 * reg=所定内 inner=法定内残業 ot=法定外残業（ot60 は60時間超の内数） hol=法定休日 night=深夜（ほかと重複）
 */
function calc_(emp, recs, leaves, cf, from, to, now, openId) {
  var byDate = {}, lv = {};
  recs.forEach(function (r) { if (r.empId === emp.id) byDate[r.date] = r; });
  leaves.forEach(function (l) { if (l.empId === emp.id && l.status !== '却下') lv[l.date] = l; });
  var sched = Number(emp.schedMin) || 480;
  var t = { days: 0, work: 0, reg: 0, inner: 0, ot: 0, ot60: 0, hol: 0, night: 0, paid: 0, special: 0, absent: 0, alerts: 0 };
  var list = [], week = 0;
  // アプリを使い始める前の日は「記録なし」にしない
  var begin = recs.reduce(function (m, r) { return r.date < m ? r.date : m; }, now.date);
  // 週40時間の判定のため、期間の初日を含む週の日曜から計算する
  for (var d = addDays_(from, -dow_(from)); d <= to; d = addDays_(d, 1)) {
    if (dow_(d) === 0) week = 0;
    var r = byDate[d], l = lv[d], off = isOff_(d, cf), inside = d >= from;
    var x = { date: d, off: off, legal: dow_(d) === cf.legalDay, holiday: holiday_(d), work: 0, reg: 0, inner: 0, ot: 0, hol: 0, night: 0, brk: 0, flags: [] };
    var ms = minutes_(r, cf), cnt = 0;
    if (ms) {
      for (var i = 0; i < ms.length; i++) {
        var m = ms[i], h = m % 1440;
        if (h >= 1320 || h < 300) x.night++;
        if (dow_(m < 1440 ? d : addDays_(d, Math.floor(m / 1440))) === cf.legalDay) { x.hol++; continue; }
        if (cnt >= DAY_LEGAL || week >= WEEK_LEGAL) x.ot++;
        else { week++; if (!off && cnt < sched) x.reg++; else x.inner++; }
        cnt++;
      }
      x.work = ms.length;
      x.brk = toMin_(r.out) - toMin_(r.in) - x.work;
      if ((x.work > 480 && x.brk < 60) || (x.work > 360 && x.brk < 45)) x.flags.push('休憩不足');
    }
    if (!inside) continue;
    if (r) {
      x.in = r.in; x.out = r.out; x.breaks = r.breaks; x.note = r.note; x.source = r.source;
      t.days++;
      if (!r.out) { if (r.id === openId) x.working = true; else x.flags.push('退勤漏れ'); }
    }
    if (l) {
      x.leave = { id: l.id, kind: l.kind, status: l.status };
      if (l.status === '承認') {
        if (/^有給/.test(l.kind)) t.paid += KINDS[l.kind];
        else if (l.kind === '欠勤') t.absent++;
        else t.special++;
      }
    } else if (!r && !off && emp.type === '月給' && d < now.date && d >= begin && (!emp.hire || d >= emp.hire)) x.flags.push('記録なし');
    ['work', 'reg', 'inner', 'ot', 'hol', 'night'].forEach(function (k) { t[k] += x[k]; });
    t.alerts += x.flags.length;
    list.push(x);
  }
  t.ot60 = Math.max(0, t.ot - OT_60H);
  return { days: list, total: t };
}

/** 総支給額の概算（税・社会保険料などの控除前）。 */
function pay_(emp, t, cf) {
  var wage = Number(emp.wage) || 0, sched = Number(emp.schedMin) || 480, monthly = emp.type === '月給';
  var unit = monthly ? wage / cf.monthHours : wage;
  var y = function (min, rate) { return Math.round(min / 60 * unit * rate); };
  var p = {
    base: monthly ? wage : y(t.reg, 1),
    inner: y(t.inner, 1),
    ot: y(t.ot - t.ot60, cf.rateOt) + y(t.ot60, cf.rateOt60),
    holiday: y(t.hol, cf.rateHoliday),
    night: y(t.night, cf.rateNight),
    leave: monthly ? 0 : y(t.paid * sched, 1),
    absent: monthly ? -Math.min(wage, y(t.absent * sched, 1)) : 0,
    allowance: Number(emp.allowance) || 0
  };
  p.total = Object.keys(p).reduce(function (s, k) { return s + p[k]; }, 0);
  return p;
}

/** 有給残。古い付与分から使い、付与から2年で時効。 */
function balance_(empId, today) {
  var gs = rows_('grant').filter(function (g) { return g.empId === empId; })
    .map(function (g) { return { id: g.id, date: g.date, days: +g.days, left: +g.days, exp: addMonths_(g.date, 24) }; })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  var all = rows_('leave').filter(function (l) { return l.empId === empId && /^有給/.test(l.kind); })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  var short = 0, pending = 0;
  all.forEach(function (l) {
    var n = KINDS[l.kind];
    if (l.status === '申請中') pending += n;
    if (l.status !== '承認') return;
    gs.forEach(function (g) {
      if (n && g.date <= l.date && l.date < g.exp) { var u = Math.min(n, g.left); g.left -= u; n -= u; }
    });
    short += n;
  });
  var live = gs.filter(function (g) { return g.date <= today && today < g.exp; });
  var out = { left: live.reduce(function (s, g) { return s + g.left; }, 0), pending: pending, short: short, grants: gs, five: null };
  // 年10日以上付与された人は、付与日から1年以内に5日の取得が必要
  var big = live.filter(function (g) { return g.days >= 10 && today < addMonths_(g.date, 12); }).pop();
  if (big) {
    var end = addMonths_(big.date, 12);
    var taken = all.reduce(function (s, l) { return s + (l.status === '承認' && l.date >= big.date && l.date < end ? KINDS[l.kind] : 0); }, 0);
    out.five = { taken: taken, until: addDays_(end, -1) };
  }
  return out;
}

/** 週5日または週30時間以上で働く人の法定付与のうち、まだ登録がない直近のもの。 */
function suggest_(emp, today) {
  if (!emp.hire) return null;
  var days = [10, 11, 12, 14, 16, 18, 20], best = null;
  for (var i = 0; i < 60; i++) {
    var d = addMonths_(emp.hire, 6 + i * 12);
    if (d > addDays_(today, 30)) break;
    best = { date: d, days: days[Math.min(i, 6)] };
  }
  var done = best && rows_('grant').some(function (g) { return g.empId === emp.id && g.date >= best.date; });
  return done ? null : best;
}

/* ───────── 認証 ───────── */

function guard_(key, max, test, msg) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
  if (n >= max) fail_('間違いが続いたため、10分ほど受け付けを止めています');
  if (test()) { c.remove(key); return; }
  c.put(key, String(n + 1), 600);
  fail_(msg);
}

function auth_(req, roles) {
  var k = String(req.k || ''), who = null;
  if (k.length >= 32) {
    if (k === prop_('kioskToken')) who = { role: 'kiosk' };
    else if (k === prop_('adminToken')) who = { role: 'admin' };
    else {
      var e = rows_('emp').filter(function (r) { return r.token === k && r.active === '1'; })[0];
      if (e) who = { role: 'emp', emp: e };
    }
  }
  if (!who) fail_('このリンクは使えません。管理者に新しいリンクをもらってください', 'link');
  if (roles.indexOf(who.role) < 0) fail_('この操作はできません');
  if (who.role === 'admin' && req.action !== 'boot' && req.action !== 'login') {
    var s = String(req.s || '');
    if (!s || CacheService.getScriptCache().get('s_' + s) !== prop_('session')) fail_('もう一度ログインしてください', 'login');
  }
  return who;
}

/* ───────── 打刻 ───────── */

/** 今の状態。日をまたぐ勤務は、出勤から16時間以内なら続きとして扱う。 */
function state_(empId, now) {
  var y = addDays_(now.date, -1), mine = rows_('rec').filter(function (r) { return r.empId === empId && (r.date === now.date || r.date === y); });
  var today = mine.filter(function (r) { return r.date === now.date; })[0];
  var prev = mine.filter(function (r) { return r.date === y; })[0];
  var rec = today && !today.out ? today
    : !today && prev && !prev.out && now.min + 1440 - toMin_(prev.in) < OPEN_LIMIT ? prev : null;
  if (!rec) return { state: today ? 'done' : 'off', today: today };
  var b = breaks_(rec.breaks), last = b[b.length - 1];
  return { state: last && last[1] == null ? 'break' : 'work', rec: rec, at: now.min + (rec.date === y ? 1440 : 0), today: today };
}
function brief_(emp, now) {
  var s = state_(emp.id, now), r = s.rec || s.today;
  return { id: emp.id, name: emp.name, state: s.state, in: r ? r.in : '', out: r ? r.out : '' };
}

function punch_(emp, act, source) {
  var now = now_(), s = state_(emp.id, now), r = s.rec, up = { updated: stamp_() }, b;
  var allowed = { off: ['in'], done: ['in'], work: ['out', 'break'], break: ['out', 'back'] }[s.state];
  if (allowed.indexOf(act) < 0) fail_('ほかの端末ですでに打刻されています。画面を更新しました', 'state');
  if (act === 'in' && s.today) { // 退勤後の再出勤。間の時間は休憩になる
    r = s.today; b = breaks_(r.breaks);
    if (now.min > toMin_(r.out)) b.push([toMin_(r.out), now.min]);
    up.breaks = breakStr_(b); up.out = '';
    set_('rec', r, up);
  } else if (act === 'in') {
    add_('rec', { empId: emp.id, date: now.date, in: hhmm_(now.min), out: '', breaks: '', note: '', source: source, updated: up.updated });
  } else {
    b = breaks_(r.breaks);
    if (act === 'break') b.push([s.at, null]);
    else if (s.state === 'break') b[b.length - 1][1] = s.at;
    up.breaks = breakStr_(b);
    if (act === 'out') up.out = hhmm_(s.at);
    set_('rec', r, up);
  }
  log_(source, emp.id, { in: '出勤', out: '退勤', break: '休憩開始', back: '休憩終了' }[act]);
  var o = brief_(emp, now);
  o.time = hhmm_(now.min);
  return o;
}

/* ───────── 操作一覧 ───────── */

function active_() { return rows_('emp').filter(function (e) { return e.active === '1'; }); }
function emp_(id) { return find_('emp', String(id)) || fail_('従業員が見つかりません'); }
function text_(s, n) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, n || 100); }
function num_(v, min, max, label) {
  var n = Number(v);
  if (v === '' || v == null || !isFinite(n) || n < min || n > max) fail_(label + 'は' + min + '〜' + max + 'で入力してください');
  return n;
}
function month_(emp, ym) {
  var cf = conf_(), now = now_(), p = period_(ym || currentYm_(now.date, cf.closingDay), cf.closingDay);
  var s = state_(emp.id, now), c = calc_(emp, rows_('rec'), rows_('leave'), cf, p.from, p.to, now, s.rec && s.rec.id);
  c.period = p;
  return c;
}
function newLeave_(emp, a, status, by) {
  if (!isDate_(a.date)) fail_('日付を選んでください');
  if (!Object.prototype.hasOwnProperty.call(KINDS, a.kind)) fail_('休暇の種類を選んでください');
  if (rows_('leave').some(function (l) { return l.empId === emp.id && l.date === a.date && l.status !== '却下'; })) fail_('その日はすでに休暇が登録されています');
  if (isOff_(a.date, conf_())) fail_('その日はもともと休みの日です');
  var l = add_('leave', { empId: emp.id, date: a.date, kind: a.kind, status: status, note: text_(a.note), updated: stamp_() });
  if (status === '承認' && /^有給/.test(a.kind)) checkBalance_(emp.id);
  log_(by, emp.id, '休暇' + (status === '承認' ? '登録' : '申請'), a.date + ' ' + a.kind);
  return l;
}
// 残日数を超えたら取り消してから知らせる
function checkBalance_(empId, undo) {
  if (balance_(empId, now_().date).short <= 0) return;
  if (undo) undo(); else { var ls = rows_('leave'); del_('leave', ls[ls.length - 1]); }
  fail_('有給の残日数が足りません');
}
function leaveView_(l) { return { id: l.id, empId: l.empId, date: l.date, kind: l.kind, status: l.status, note: l.note }; }
function summary_(emp, ym, cf) {
  var c = month_(emp, ym);
  return { id: emp.id, name: emp.name, type: emp.type, total: c.total, pay: pay_(emp, c.total, cf), days: c.days };
}

var ACTIONS = {
  boot: { roles: ['kiosk', 'emp', 'admin'], run: function (a, who) {
    var now = now_(), o = { role: who.role, company: conf_().company, now: Date.now() };
    if (who.role === 'kiosk') o.emps = active_().map(function (e) { return brief_(e, now); });
    if (who.role === 'emp') o.me = brief_(who.emp, now);
    return o;
  } },
  punch: { roles: ['kiosk', 'emp'], write: true, run: function (a, who) {
    if (who.role === 'emp') return punch_(who.emp, a.act, 'スマホ');
    var e = emp_(a.empId);
    if (e.active !== '1') fail_('従業員が見つかりません');
    guard_('pin_' + e.id, 5, function () { return hash_(e.id, String(a.pin)) === e.pinHash; }, '暗証番号が違います');
    return punch_(e, a.act, '店舗端末');
  } },

  /* 従業員本人 */
  myMonth: { roles: ['emp'], run: function (a, who) {
    var c = month_(who.emp, a.ym), b = balance_(who.emp.id, now_().date);
    c.balance = { left: b.left, pending: b.pending };
    c.leaves = rows_('leave').filter(function (l) { return l.empId === who.emp.id && l.date >= addDays_(now_().date, -60); })
      .map(leaveView_).sort(function (x, y) { return x.date < y.date ? 1 : -1; });
    return c;
  } },
  askLeave: { roles: ['emp'], write: true, run: function (a, who) {
    newLeave_(who.emp, a, '申請中', '本人');
    return true;
  } },
  cancelLeave: { roles: ['emp'], write: true, run: function (a, who) {
    var l = find_('leave', String(a.id));
    if (!l || l.empId !== who.emp.id || l.status !== '申請中') fail_('取り消せるのは申請中のものだけです');
    del_('leave', l); log_('本人', who.emp.id, '休暇申請の取消', l.date + ' ' + l.kind);
    return true;
  } },

  /* 管理者 */
  login: { roles: ['admin'], run: function (a) {
    guard_('admin', 5, function () { return !!prop_('adminHash') && hash_('admin', String(a.pw)) === prop_('adminHash'); }, 'パスワードが違います');
    var s = token_();
    CacheService.getScriptCache().put('s_' + s, prop_('session'), 21600);
    return s;
  } },
  today: { roles: ['admin'], run: function () {
    var now = now_(), names = {};
    rows_('emp').forEach(function (e) { names[e.id] = e.name; });
    var cf = conf_(), leaves = rows_('leave'), ym = currentYm_(now.date, cf.closingDay), prev = addMonths_(ym + '-01', -1).slice(0, 7);
    return {
      date: now.date, ym: ym,
      emps: active_().map(function (e) {
        var o = brief_(e, now), l = leaves.filter(function (x) { return x.empId === e.id && x.date === now.date && x.status === '承認'; })[0];
        o.leave = l ? l.kind : '';
        return o;
      }),
      pending: leaves.filter(function (l) { return l.status === '申請中'; }).map(function (l) {
        var v = leaveView_(l); v.name = names[l.empId] || ''; v.left = balance_(l.empId, now.date).left; return v;
      }).sort(function (x, y) { return x.date < y.date ? -1 : 1; }),
      // 締めた直後でも直せるよう、前月分もあわせて確認する
      fix: active_().reduce(function (out, e) {
        return out.concat(month_(e, prev).days.concat(month_(e).days).filter(function (d) { return d.flags.length; }).map(function (d) { return { id: e.id, name: e.name, date: d.date, flags: d.flags }; }));
      }, []).sort(function (x, y) { return x.date < y.date ? 1 : -1; }),
      five: active_().map(function (e) { return { id: e.id, name: e.name, five: balance_(e.id, now.date).five }; })
        .filter(function (x) { return x.five && x.five.taken < 5 && x.five.until < addMonths_(now.date, 4); })
    };
  } },
  month: { roles: ['admin'], run: function (a) {
    var cf = conf_(), now = now_(), p = period_(a.ym || currentYm_(now.date, cf.closingDay), cf.closingDay), recs = rows_('rec');
    return { period: p, rows: rows_('emp').filter(function (e) {
      return e.active === '1' || recs.some(function (r) { return r.empId === e.id && r.date >= p.from && r.date <= p.to; });
    }).map(function (e) { return summary_(e, p.ym, cf); }) };
  } },
  empMonth: { roles: ['admin'], run: function (a) {
    var e = emp_(a.empId), c = month_(e, a.ym);
    c.emp = { id: e.id, name: e.name, type: e.type };
    c.pay = pay_(e, c.total, conf_());
    return c;
  } },
  saveDay: { roles: ['admin'], write: true, run: function (a) {
    var e = emp_(a.empId);
    if (!isDate_(a.date) || a.date > now_().date) fail_('日付が正しくありません');
    var r = rows_('rec').filter(function (x) { return x.empId === e.id && x.date === a.date; })[0];
    var before = r ? r.in + '〜' + r.out + ' 休憩 ' + (r.breaks || 'なし') : '記録なし';
    if (a.remove) {
      if (r) { del_('rec', r); log_('管理者', e.id, '勤務記録の削除', a.date + ' ' + before); }
      return true;
    }
    var s = parseTime_(a.in), end = a.out ? parseTime_(a.out, s) : null;
    if (s >= 1440) fail_('出勤は 0:00〜23:59 で入力してください');
    if (end != null && (end <= s || end - s > 1440)) fail_('退勤は出勤より後の時刻にしてください');
    var pos = s, list = (a.breaks || []).filter(function (b) { return b[0] || b[1]; }).map(function (b) {
      if (!b[0] || (!b[1] && end != null)) fail_('休憩は開始と終了の両方を入力してください');
      var x = parseTime_(b[0], pos), y = b[1] ? parseTime_(b[1], x) : null;
      if (x < pos || (y != null && y <= x) || (end != null && y > end)) fail_('休憩は出勤から退勤までの間に、早い順で入力してください');
      pos = y == null ? 9999 : y;
      return [x, y];
    });
    var o = { in: hhmm_(s), out: end == null ? '' : hhmm_(end), breaks: breakStr_(list), note: text_(a.note), source: '管理者修正', updated: stamp_() };
    if (r) set_('rec', r, o); else { o.empId = e.id; o.date = a.date; add_('rec', o); }
    log_('管理者', e.id, '勤務記録の修正', a.date + ' ' + before + ' → ' + o.in + '〜' + o.out + ' 休憩 ' + (o.breaks || 'なし'));
    return true;
  } },
  decide: { roles: ['admin'], write: true, run: function (a) {
    var l = find_('leave', String(a.id));
    if (!l || l.status !== '申請中') fail_('この申請はすでに処理されています');
    set_('leave', l, { status: a.yes ? '承認' : '却下', updated: stamp_() });
    if (a.yes && /^有給/.test(l.kind)) checkBalance_(l.empId, function () { set_('leave', find_('leave', l.id), { status: '申請中' }); });
    log_('管理者', l.empId, '休暇' + l.status, l.date + ' ' + l.kind);
    return true;
  } },
  addLeave: { roles: ['admin'], write: true, run: function (a) { newLeave_(emp_(a.empId), a, '承認', '管理者'); return true; } },
  delLeave: { roles: ['admin'], write: true, run: function (a) {
    var l = find_('leave', String(a.id)) || fail_('見つかりません');
    del_('leave', l); log_('管理者', l.empId, '休暇の削除', l.date + ' ' + l.kind);
    return true;
  } },
  emps: { roles: ['admin'], run: function () {
    var t = now_().date;
    return rows_('emp').map(function (e) {
      return { id: e.id, name: e.name, type: e.type, wage: e.wage, allowance: e.allowance, schedMin: e.schedMin, hire: e.hire, active: e.active === '1',
        link: prop_('url') ? link_(e.token) : '', balance: balance_(e.id, t), suggest: suggest_(e, t),
        leaves: rows_('leave').filter(function (l) { return l.empId === e.id; }).map(leaveView_).sort(function (x, y) { return x.date < y.date ? 1 : -1; }).slice(0, 40) };
    });
  } },
  saveEmp: { roles: ['admin'], write: true, run: function (a) {
    var o = { name: text_(a.name, 40), type: a.type === '月給' ? '月給' : '時給', active: a.active === false ? '0' : '1', hire: a.hire || '',
      wage: num_(a.wage, 0, 9999999, '給与'), allowance: num_(a.allowance || 0, 0, 9999999, '手当'), schedMin: Math.round(num_(a.hours, 0.5, 8, '1日の所定労働時間') * 60) };
    if (!o.name) fail_('氏名を入力してください');
    if (o.hire && !isDate_(o.hire)) fail_('入社日が正しくありません');
    var pin = String(a.pin || '');
    if (pin && !/^\d{4}$/.test(pin)) fail_('暗証番号は数字4けたにしてください');
    if (!a.id && !pin) fail_('暗証番号（数字4けた）を決めてください');
    var e = a.id ? emp_(a.id) : null;
    if (e) set_('emp', e, o); else { o.id = 'e' + id_().slice(1, 9); o.token = token_(); o.pinHash = ''; e = add_('emp', o); e = emp_(e.id); }
    if (pin) set_('emp', emp_(e.id), { pinHash: hash_(e.id, pin) });
    log_('管理者', e.id, a.id ? '従業員の変更' : '従業員の追加', o.name + ' ' + o.type + ' ' + o.wage);
    return e.id;
  } },
  relink: { roles: ['admin'], write: true, run: function (a) {
    var e = emp_(a.id);
    set_('emp', e, { token: token_() }); log_('管理者', e.id, '個人リンクの再発行');
    return true;
  } },
  addGrant: { roles: ['admin'], write: true, run: function (a) {
    var e = emp_(a.empId), n = num_(a.days, 0.5, 40, '付与日数');
    if (!isDate_(a.date)) fail_('付与日を選んでください');
    if (n * 2 % 1) fail_('付与日数は0.5日単位で入力してください');
    add_('grant', { empId: e.id, date: a.date, days: n }); log_('管理者', e.id, '有給付与', a.date + ' ' + n + '日');
    return true;
  } },
  delGrant: { roles: ['admin'], write: true, run: function (a) {
    var g = find_('grant', String(a.id)) || fail_('見つかりません');
    del_('grant', g); log_('管理者', g.empId, '有給付与の削除', g.date + ' ' + g.days + '日');
    return true;
  } },
  conf: { roles: ['admin'], run: function () { return conf_(); } },
  saveConf: { roles: ['admin'], write: true, run: function (a) {
    var days = (a.offDays || []).map(Number).filter(function (n) { return n >= 0 && n <= 6; });
    var extra = split_(a.extraOff);
    extra.forEach(function (d) { if (!isDate_(d)) fail_('休業日は 2027-01-01 のように入力してください（' + text_(d, 20) + '）'); });
    var o = {
      company: text_(a.company, 40) || fail_('会社名を入力してください'),
      closingDay: num_(a.closingDay, 0, 28, '締め日'), offDays: days.join(','), holidayOff: a.holidayOff ? '1' : '0', legalDay: a.legalDay === '' ? '' : num_(a.legalDay, 0, 6, '法定休日'),
      extraOff: extra.sort().join(' '), autoBreak: num_(a.autoBreak, 0, 120, '自動で引く休憩'), monthHours: num_(a.monthHours, 1, 200, '月平均所定労働時間'),
      rateOt: num_(a.rateOt, 1.25, 3, '残業の割増率'), rateOt60: num_(a.rateOt60, 1.5, 3, '60時間超の割増率'),
      rateHoliday: num_(a.rateHoliday, 1.35, 3, '休日の割増率'), rateNight: num_(a.rateNight, 0.25, 2, '深夜の割増率')
    };
    Object.keys(o).forEach(function (k) {
      var r = find_('conf', k);
      if (r) { if (r.value !== String(o[k])) set_('conf', r, { value: o[k] }); } else add_('conf', { id: k, value: o[k] });
    });
    log_('管理者', '', '設定の変更', JSON.stringify(o));
    return true;
  } }
};
