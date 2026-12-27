/* Apps Script の代わり（デモとテスト専用。メモリ上だけで動く） */
function gasMock(clock) {
  const sheets = {}, props = {}, cache = {};
  const mkSheet = () => {
    const d = []; let max = 1000;
    return {
      getMaxRows: () => max, insertRowsAfter(_, n) { max += n; },
      d, getLastRow: () => d.length, setFrozenRows() {}, deleteRow(r) { d.splice(r - 1, 1); },
      getRange(r, c, nr, nc) {
        if (r + nr - 1 > max) throw new Error('範囲がシートの外です');
        const g = {
          setNumberFormat: () => g,
          getDisplayValues: () => d.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)),
          setValues(v) { v.forEach((x, i) => { d[r - 1 + i] = x.map(s => String(s).replace(/^'/, '')); }); return g; }
        };
        return g;
      }
    };
  };
  const ss = { getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = mkSheet()) };
  let seq = 0;
  return {
    sheets,
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush() {}, getUi() { throw new Error('no ui'); } },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty(k, v) { props[k] = String(v); } }) },
    CacheService: { getScriptCache: () => ({ get: k => cache[k] ?? null, put(k, v) { cache[k] = v; }, remove(k) { delete cache[k]; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    Utilities: {
      DigestAlgorithm: {}, Charset: {},
      getUuid() { seq++; const h = () => Math.floor(Math.random() * 65536).toString(16).padStart(4, '0'); return [h() + h(), h(), h(), h(), seq.toString(16).padStart(12, '0')].join('-'); },
      computeDigest(_, s) { // 本番は SHA-256。ここでは区別できれば十分
        const out = []; let h = 2166136261;
        for (let i = 0; i < 32; i++) { for (const c of s + i) h = Math.imul(h ^ c.codePointAt(0), 16777619); out.push((h >>> 8 & 255) - 128); }
        return out;
      },
      formatDate(d, tz, f) {
        const s = new Date(clock().getTime() + 9 * 36e5).toISOString();
        return f.replace('yyyy-MM-dd', s.slice(0, 10)).replace('HH:mm:ss', s.slice(11, 19)).replace('HH:mm', s.slice(11, 16));
      }
    }
  };
}
if (typeof module !== 'undefined') module.exports = gasMock;
