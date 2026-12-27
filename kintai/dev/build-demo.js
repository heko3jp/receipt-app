// 実行: node kintai/dev/build-demo.js 出力先.html
// 本番と同じ Code.gs と index.html を、架空のデータで1枚のページにまとめる
const fs = require('fs'), path = require('path'), r = f => fs.readFileSync(path.join(__dirname, f), 'utf8');
const seed = r('demo-seed.js');
const html = r('../index.html')
  .replace('<title>勤怠</title>', `<title>勤怠アプリのデモ</title>
<meta name="claude:search" content="従業員の出勤・退勤・休憩を記録する勤怠アプリのデモ。店舗端末、従業員のスマホ、管理者の3つの画面を切り替えて、打刻、月ごとの集計、有給の申請と承認を試せる。青い帯に大きな時計がある。タイムカード、勤怠管理とも呼ばれる。">
<style>.demo{background:var(--soft);padding-block:10px}.demo .wrap{display:flex;flex-wrap:wrap;gap:8px;align-items:center}.demo .btn[aria-pressed=true]{background:var(--ink);color:var(--bg)}.demo p{flex:1 1 220px;font-size:14px}</style>`)
  .replace('<div id="app">', () => `<div class="demo"><div class="wrap"><button class="btn" data-demo="kiosk">店舗端末</button><button class="btn" data-demo="emp">従業員のスマホ</button><button class="btn" data-demo="admin">管理者</button><p id="hint"></p></div></div>\n<div id="app">`)
  .replace('<script>\n{', () => `<script>\n${r('gas-mock.js')}\n</script>\n<script>\n(() => {\nconst { SpreadsheetApp, PropertiesService, CacheService, LockService, Utilities } = gasMock(() => window.DEMO_CLOCK || new Date());\n${r('../Code.gs')}\n${seed}\n})();\n</script>\n<script>\n{`)
  .replace('</body>', () => `<script>\n${r('demo-bar.js')}\n</script>\n</body>`);
fs.writeFileSync(process.argv[2], html);
