{
  const hint = { kiosk: '暗証番号は全員 1234 です。人物と記録は架空で、開き直すと元に戻ります。', emp: '見本 太郎さんのスマホ画面です。人物と記録は架空で、開き直すと元に戻ります。', admin: 'パスワードは demo1234 です。人物と記録は架空で、開き直すと元に戻ります。' };
  const go = r => { document.querySelectorAll('[data-demo]').forEach(b => b.setAttribute('aria-pressed', b.dataset.demo === r)); document.getElementById('hint').textContent = hint[r]; window.startApp(window.DEMO_KEYS[r]); };
  document.querySelectorAll('[data-demo]').forEach(b => b.onclick = () => go(b.dataset.demo));
  go('kiosk');
}
