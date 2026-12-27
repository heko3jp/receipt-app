// 架空の従業員と、先月からの勤務記録
setup_(); setProp_('adminHash', hash_('admin', 'demo1234')); setProp_('url', 'https://script.google.com/macros/s/sample/exec');
const login = api({ k: prop_('adminToken'), action: 'login', args: { pw: 'demo1234' } }).data;
const adm = (action, args) => { const r = api({ k: prop_('adminToken'), s: login, action, args }); if (!r.ok) console.warn(action, r.error); return r.data; };
const people = [['見本 太郎', '月給', 310000, 10000, 8, '2019-04-01'], ['見本 花子', '月給', 260000, 8000, 8, '2022-10-01'], ['見本 次郎', '月給', 240000, 12000, 8, '2024-06-01'],
  ['見本 三郎', '時給', 1350, 5000, 8, '2025-04-01'], ['見本 春子', '時給', 1200, 3000, 6, '2024-01-15'], ['見本 夏男', '時給', 1150, 0, 5, '2026-08-01']]
  .map(([name, type, wage, allowance, hours, hire]) => ({ id: adm('saveEmp', { name, type, wage, allowance, hours, hire, pin: '1234' }), hours, hire }));
const T0 = now_(), cf0 = conf_(), from0 = period_(addMonths_(currentYm_(T0.date, 25) + '-01', -1).slice(0, 7), 25).from;
people.slice(0, 5).forEach((p, i) => { const s = suggest_({ id: p.id, hire: p.hire }, addDays_(T0.date, -30)); if (s && i !== 2) adm('addGrant', { empId: p.id, date: s.date, days: s.days }); });
const leaveDays = {};
people.slice(0, 4).forEach((p, i) => { let d = addDays_(T0.date, -9 - i * 4); while (isOff_(d, cf0)) d = addDays_(d, -1); if (i !== 2) { adm('addLeave', { empId: p.id, date: d, kind: '有給' }); leaveDays[p.id + d] = 1; } });
people.forEach((p, i) => {
  for (let d = from0, n = 0; d < T0.date; d = addDays_(d, 1), n++) {
    if (isOff_(d, cf0) || dow_(d) === 1 + i || leaveDays[p.id + d]) { if (dow_(d) === 1 + i && p.hire && i < 3 && !leaveDays[p.id + d]) add_('leave', { empId: p.id, date: d, kind: '特別休暇', status: '承認', note: 'シフト休' }); continue; }
    const s = 535 - (n * 7 + i * 3) % 11, e = 540 + p.hours * 60 + 60 + (i < 4 ? [2, 35, 8, 70, 4, 125, 15][(n + i) % 7] : 3);
    const miss = i === 3 && addDays_(d, 3) >= T0.date && !leaveDays.miss; if (miss) leaveDays.miss = 1;
    add_('rec', { empId: p.id, date: d, in: hhmm_(s), out: miss ? '' : hhmm_(e), breaks: '12:00-13:00', source: '店舗端末' });
  }
});
[['in', 0], ['in', 1], ['in', 2]].forEach(([, i]) => {
  const m = Math.max(0, Math.min(T0.min, 1439) - 200 + i * 6);
  add_('rec', { empId: people[i].id, date: T0.date, in: hhmm_(m), out: '', breaks: i === 1 ? hhmm_(Math.max(m, T0.min - 10)) + '-' : '', source: '店舗端末' });
});
let ask0 = addDays_(T0.date, 12); while (isOff_(ask0, cf0)) ask0 = addDays_(ask0, 1);
api({ k: find_('emp', people[1].id).token, action: 'askLeave', args: { date: ask0, kind: '有給', note: '私用のため' } });
window.DEMO_API = req => new Promise(ok => setTimeout(() => ok(JSON.parse(JSON.stringify(api(req)))), 60));
window.DEMO_KEYS = { kiosk: prop_('kioskToken'), emp: find_('emp', people[0].id).token, admin: prop_('adminToken') };
