// 実行: node kintai/dev/test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert'), path = require('path');
const gasMock = require('./gas-mock.js');
const src = fs.readFileSync(path.join(__dirname, '../Code.gs'), 'utf8');
let clock;
const at = s => { clock = new Date(s + ':00+09:00'); };
function boot(over = {}) {
  at('2026-12-01T08:55');
  const m = gasMock(() => clock), g = vm.createContext({ ...m, console });
  vm.runInContext(src, g);
  g.setup_(); g.setProp_('adminHash', g.hash_('admin', 'password1')); g.setProp_('url', 'https://script.google.com/x/exec');
  const raw = (k, action, args, s) => JSON.parse(JSON.stringify(g.api({ k, s, action, args })));
  const ok = r => { assert(r.ok, r.error); return r.data; };
  const ak = g.prop_('adminToken'), kk = g.prop_('kioskToken'), s = ok(raw(ak, 'login', { pw: 'password1' }));
  const admin = (a, x) => ok(raw(ak, a, x, s)), adminBad = (a, x) => { const r = raw(ak, a, x, s); assert(!r.ok); return r.error; };
  if (Object.keys(over).length) admin('saveConf', { ...admin('conf'), legalDay: 0, ...over, extraOff: over.extraOff || '' });
  const hire = (o = {}) => { const id = admin('saveEmp', { name: 'テスト', type: '時給', wage: 1200, hours: 8, hire: '2024-04-01', pin: '1234', ...o }); return { id, k: g.find_('emp', id).token }; };
  const day = (id, date, i, o, ...breaks) => admin('saveDay', { empId: id, date, in: i, out: o, breaks });
  return { g, raw, ok, ak, kk, s, admin, adminBad, hire, day, sheets: m.sheets };
}
const T = {
  '公開関数は想定したものだけ'() {
    const names = [...src.matchAll(/^function (\w+)/gm)].map(m => m[1]).filter(n => !n.endsWith('_'));
    assert.deepEqual(names.sort(), ['api', 'doGet', 'menuLinks', 'menuPassword', 'menuReissue', 'menuSetup', 'menuUrl', 'onOpen']);
    const { g } = boot();
    names.filter(n => /^(menu|onOpen)/.test(n)).forEach(n => assert.throws(() => g[n](), /no ui/));
  },
  '25日締めと月末締めの期間'() {
    const { g } = boot(), p = (...a) => { const x = g.period_(...a); return x.from + '/' + x.to; };
    assert.equal(p('2026-12', 25), '2026-11-26/2026-12-25'); assert.equal(p('2027-01', 25), '2026-12-26/2027-01-25');
    assert.equal(p('2027-03', 28), '2027-03-01/2027-03-28'); assert.equal(p('2028-02', 0), '2028-02-01/2028-02-29');
    assert.equal(g.currentYm_('2026-12-25', 25), '2026-12'); assert.equal(g.currentYm_('2026-12-26', 25), '2027-01');
  },
  'スマホで1日の打刻'() {
    const x = boot(), e = x.hire(), p = act => x.ok(x.raw(e.k, 'punch', { act }));
    at('2026-12-01T09:00'); p('in'); at('2026-12-01T12:00'); p('break'); at('2026-12-01T13:00'); p('back'); at('2026-12-01T19:30'); assert.equal(p('out').state, 'done');
    const d = x.ok(x.raw(e.k, 'myMonth', {})).days.find(d => d.date === '2026-12-01');
    assert.deepEqual([d.work, d.brk, d.reg, d.ot], [570, 60, 480, 90]);
  },
  '再出勤の間は休憩、休憩中の退勤もできる'() {
    const x = boot(), e = x.hire(), p = act => x.raw(e.k, 'punch', { act });
    at('2026-12-01T09:00'); p('in'); at('2026-12-01T12:00'); p('out'); at('2026-12-01T14:00'); p('in'); at('2026-12-01T16:00'); p('break'); at('2026-12-01T16:30'); assert(p('out').ok);
    const d = x.admin('empMonth', { empId: e.id }).days.find(d => d.in);
    assert.equal(d.breaks, '12:00-14:00 16:00-16:30'); assert.equal(d.work, 300);
  },
  '締めた直後は前月分の打刻漏れも出る'() {
    const x = boot(), e = x.hire(); at('2026-12-24T09:00'); x.raw(e.k, 'punch', { act: 'in' }); at('2026-12-27T09:00');
    assert.deepEqual(x.admin('today').fix.map(f => f.date), ['2026-12-24']);
  },
  '1000行を超えても記録できる'() {
    const x = boot(), e = x.hire();
    for (let i = 0; i < 1005; i++) x.g.add_('rec', { empId: 'old', date: '2020-01-01', in: '09:00', out: '18:00' });
    assert(x.raw(e.k, 'punch', { act: 'in' }).ok);
  },
  '月給者の記録なしは利用開始日から'() {
    const x = boot(), e = x.hire({ type: '月給', wage: 200000 }); at('2026-12-02T09:00'); x.raw(e.k, 'punch', { act: 'in' }); at('2026-12-02T18:00'); x.raw(e.k, 'punch', { act: 'out' }); at('2026-12-04T09:00');
    assert.deepEqual(x.admin('empMonth', { empId: e.id }).days.filter(d => d.flags.includes('記録なし')).map(d => d.date), ['2026-12-03']);
  },
  '祝日・振替休日・国民の休日'() {
    const { g } = boot(), l = y => Object.keys(g.holidays_(y)).sort().map(d => d.slice(5)).join(' ');
    assert.equal(l(2026), '01-01 01-12 02-11 02-23 03-20 04-29 05-03 05-04 05-05 05-06 07-20 08-11 09-21 09-22 09-23 10-12 11-03 11-23');
    assert.equal(l(2027), '01-01 01-11 02-11 02-23 03-21 03-22 04-29 05-03 05-04 05-05 07-19 08-11 09-20 09-23 10-11 11-03 11-23');
    assert.equal(l(2024), '01-01 01-08 02-11 02-12 02-23 03-20 04-29 05-03 05-04 05-05 05-06 07-15 08-11 08-12 09-16 09-22 09-23 10-14 11-03 11-04 11-23');
  },
  '祝日は休み扱い、設定で外せる'() {
    const x = boot(), e = x.hire(); at('2027-01-02T09:00'); x.day(e.id, '2027-01-01', '9:00', '15:00');
    const day = () => x.admin('empMonth', { empId: e.id }).days.find(d => d.date === '2027-01-01');
    assert.deepEqual([day().off, day().inner, day().hol, day().holiday], [true, 360, 0, '元日']);
    assert(!x.raw(e.k, 'askLeave', { date: '2027-01-11', kind: '有給' }).ok);
    const c = x.admin('conf'); x.admin('saveConf', { ...c, holidayOff: false, extraOff: '' }); assert.equal(day().off, false);
  },
  '二重打刻は拒否'() {
    const x = boot(), e = x.hire(); x.raw(e.k, 'punch', { act: 'in' });
    assert.equal(x.raw(e.k, 'punch', { act: 'in' }).code, 'state');
  },
  '日またぎと深夜'() {
    const x = boot(), e = x.hire();
    at('2026-12-01T18:00'); x.raw(e.k, 'punch', { act: 'in' }); at('2026-12-02T01:00'); x.raw(e.k, 'punch', { act: 'out' });
    const d = x.admin('empMonth', { empId: e.id }).days.find(d => d.in);
    assert.deepEqual([d.date, d.out, d.night, d.work], ['2026-12-01', '25:00', 180, 420]); assert.deepEqual(d.flags, ['休憩不足']);
  },
  '退勤漏れは翌朝の出勤を妨げない'() {
    const x = boot(), e = x.hire(); at('2026-12-01T09:00'); x.raw(e.k, 'punch', { act: 'in' });
    at('2026-12-02T08:50'); assert(x.raw(e.k, 'punch', { act: 'in' }).ok);
    const ds = x.admin('empMonth', { empId: e.id }).days.filter(d => d.in);
    assert.deepEqual(ds[0].flags, ['退勤漏れ']); assert(ds[1].working && !ds[1].flags.length);
  },
  '法定休日は暦日で分ける'() {
    const x = boot(), e = x.hire(); at('2026-12-20T12:00');
    x.day(e.id, '2026-12-05', '20:00', '02:00'); // 土→日
    const d = x.admin('empMonth', { empId: e.id }).days.find(d => d.in);
    assert.deepEqual([d.inner + d.reg, d.hol, d.night], [240, 120, 240]);
  },
  '週40時間超は残業（締め日をまたぐ週も）'() {
    const x = boot(), e = x.hire(); at('2026-12-31T12:00');
    for (const d of ['21', '22', '23', '24', '25', '26']) x.day(e.id, '2026-12-' + d, '9:00', '18:00', ['12:00', '13:00']);
    assert.equal(x.admin('empMonth', { empId: e.id, ym: '2026-12' }).total.ot, 0);
    assert.equal(x.admin('empMonth', { empId: e.id, ym: '2027-01' }).total.ot, 480);
  },
  '短時間勤務の法定内残業と給与'() {
    const x = boot(), e = x.hire({ hours: 6 }); at('2026-12-20T12:00');
    x.day(e.id, '2026-12-01', '9:00', '19:00', ['12:00', '13:00']);
    const c = x.admin('empMonth', { empId: e.id });
    assert.deepEqual([c.total.reg, c.total.inner, c.total.ot], [360, 120, 60]);
    assert.equal(c.pay.total, 7200 + 2400 + 1500);
  },
  '月給: 残業・欠勤・手当・60時間超'() {
    const x = boot({ monthHours: 160 }), cf = x.admin('conf');
    const p = x.g.pay_({ type: '月給', wage: '320000', allowance: '10000', schedMin: '480' }, { reg: 9600, inner: 0, ot: 3720, ot60: 120, hol: 60, night: 60, paid: 1, absent: 1 }, cf);
    assert.deepEqual([p.base, p.ot, p.holiday, p.night, p.absent, p.allowance], [320000, 150000 + 6000, 2700, 500, -16000, 10000]);
    assert.equal(p.total, 473200);
  },
  '自動休憩は休憩の打刻がない日だけ'() {
    const x = boot({ autoBreak: 60 }), e = x.hire(); at('2026-12-20T12:00');
    x.day(e.id, '2026-12-01', '9:00', '18:00'); x.day(e.id, '2026-12-02', '9:00', '18:00', ['12:00', '12:45']); x.day(e.id, '2026-12-03', '9:00', '14:00');
    assert.deepEqual(x.admin('empMonth', { empId: e.id }).days.filter(d => d.in).map(d => d.work), [480, 495, 300]);
  },
  '有給: 申請→承認→残日数、不足は拒否、時効'() {
    const x = boot(), e = x.hire(), ask = (date, kind) => x.raw(e.k, 'askLeave', { date, kind });
    x.admin('addGrant', { empId: e.id, date: '2024-10-01', days: 10 }); // 2026-10-01 に時効
    x.admin('addGrant', { empId: e.id, date: '2026-10-01', days: 1 });
    assert.equal(x.ok(x.raw(e.k, 'myMonth', {})).balance.left, 1);
    assert(ask('2026-12-03', '有給(半日)').ok); assert(!ask('2026-12-03', '有給').ok); assert(!ask('2026-12-06', '有給').ok); ask('2026-12-04', '有給');
    const p = x.admin('today').pending; assert.equal(p.length, 2);
    x.admin('decide', { id: p[0].id, yes: true }); assert.match(x.adminBad('decide', { id: p[1].id, yes: true }), /足りません/);
    assert.equal(x.admin('today').pending.length, 1);
    assert.equal(x.admin('emps')[0].balance.left, 0.5);
    assert.match(x.adminBad('addLeave', { empId: e.id, date: '2026-12-07', kind: '有給' }), /足りません/);
    assert.equal(x.g.rows_('leave').length, 2);
  },
  '法定付与の候補と年5日'() {
    const x = boot(), e = x.hire();
    assert.deepEqual(x.admin('emps')[0].suggest, { date: '2026-10-01', days: 12 });
    x.admin('addGrant', { empId: e.id, date: '2026-10-01', days: 12 });
    const v = x.admin('emps')[0]; assert.equal(v.suggest, null); assert.deepEqual(v.balance.five, { taken: 0, until: '2027-09-30' });
  },
  '権限: 役割ごとに拒否し、給与は本人画面に出さない'() {
    const x = boot(), e = x.hire(), f = x.hire({ name: '別人', pin: '9999' });
    for (const k of [e.k, x.kk]) assert(!x.raw(k, 'month', {}).ok);
    assert(!x.raw(x.kk, 'myMonth', {}).ok); assert.equal(x.raw(x.ak, 'month', {}).code, 'login'); assert.equal(x.raw('', 'boot').code, 'link');
    for (const n of ['constructor', '__proto__', 'toString']) assert(!x.raw(x.ak, n, {}, x.s).ok);
    assert(!JSON.stringify(x.raw(e.k, 'myMonth', {})).match(/pay"|wage|token/)); assert(!JSON.stringify(x.raw(x.kk, 'boot')).match(/wage|token|pin/));
    x.raw(e.k, 'askLeave', { date: '2026-12-03', kind: '欠勤' });
    assert(!x.raw(f.k, 'cancelLeave', { id: x.g.rows_('leave')[0].id }).ok);
    x.admin('relink', { id: e.id }); assert.equal(x.raw(e.k, 'boot').code, 'link');
    x.admin('saveEmp', { id: f.id, name: '別人', type: '時給', wage: 1, hours: 8, active: false }); assert.equal(x.raw(f.k, 'boot').code, 'link');
  },
  '暗証番号は5回間違えると止まる'() {
    const x = boot(), e = x.hire(), p = pin => x.raw(x.kk, 'punch', { empId: e.id, pin, act: 'in' });
    for (let i = 0; i < 5; i++) assert.match(p('0000').error, /違います/);
    assert.match(p('1234').error, /止めています/);
  },
  '数式の無害化と修正ログ'() {
    const x = boot(), e = x.hire(); at('2026-12-02T12:00');
    assert.equal(x.g.cell_('=1+1'), "'=1+1");
    x.day(e.id, '2026-12-01', '0900', '18:00', ['12:00', '13:00']); x.day(e.id, '2026-12-01', '9:00', '17:00');
    const log = x.g.rows_('log').pop(); assert.match(log.detail, /09:00〜18:00 休憩 12:00-13:00 → 09:00〜17:00/);
    assert.match(x.adminBad('saveDay', { empId: e.id, date: '2026-12-01', in: '9:00', out: '18:00', breaks: [['19:00', '20:00']] }), /休憩/);
  }
};
let bad = 0;
for (const [n, f] of Object.entries(T)) try { f(); console.log('ok  ', n); } catch (e) { bad++; console.log('FAIL', n, '\n', e.stack); }
process.exit(bad ? 1 : 0);
