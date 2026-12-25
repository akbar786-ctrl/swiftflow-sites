/* Turns other apps' exports into one shape: {lifts:[{d,ex,w,r}], food:[{d,n,k,p,c,f}], kg:{date:kg}}.
   w is kg, d is YYYY-MM-DD or "" when the source gives no date. */
const Parse = (() => {
  const pad = n => String(n).padStart(2, '0');
  const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const num = v => { if (typeof v === 'number') return v; let s = String(v ?? '').trim();
    s = /,\d{3}(\D|$)/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.');
    const n = parseFloat(s); return Number.isFinite(n) ? n : 0; };
  const r1 = n => Math.round(n * 10) / 10;
  const LB = 0.45359237;
  const empty = () => ({ lifts: [], food: [], kg: {} });

  function mk(y, m, d) {
    y = +y < 100 ? 2000 + +y : +y;
    const t = new Date(y, m - 1, d);
    return t.getMonth() === m - 1 && t.getDate() === +d ? iso(t) : '';
  }
  // us: true when the file uses month first
  function date(v, us) {
    if (v instanceof Date) return isNaN(v) ? '' : iso(new Date(+v + 6e4));
    const s = String(v ?? '').trim();
    let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return mk(m[1], m[2], m[3]);
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})\b/);
    if (m) return us ? mk(m[3], m[1], m[2]) : mk(m[3], m[2], m[1]);
    if (/[a-z]{3}/i.test(s) && /\d{4}/.test(s)) { const t = new Date(s.replace(/(\d)(st|nd|rd|th)\b/i, '$1')); if (!isNaN(t)) return iso(t); }
    return '';
  }
  const isUS = vals => {
    let us = false;
    for (const v of vals) { const m = String(v ?? '').match(/^(\d{1,2})[-/.](\d{1,2})[-/.]\d{2,4}/);
      if (m) { if (+m[1] > 12) return false; if (+m[2] > 12) us = true; } }
    return us;
  };

  function csv(text) {
    text = text.replace(/^\uFEFF/, '');
    const head = text.slice(0, (text + '\n').indexOf('\n'));
    const sep = [',', ';', '\t'].sort((a, b) => head.split(b).length - head.split(a).length)[0];
    const rows = []; let row = [], cell = '', q = false;
    for (let i = 0; i < text.length; i++) { const c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"') q = true;
      else if (c === sep) { row.push(cell); cell = ''; }
      else if (c === '\n') { row.push(cell.replace(/\r$/, '')); rows.push(row); row = []; cell = ''; }
      else cell += c; }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(r => r.some(c => String(c).trim()));
  }

  function table(rows) {
    const out = empty();
    let hi = rows.findIndex(r => r.some(c => /date|start_time|^day$/i.test(String(c ?? ''))));
    if (hi < 0) return out;
    const H = rows[hi].map(c => String(c ?? '').trim().toLowerCase()), body = rows.slice(hi + 1);
    const col = (re, not) => H.findIndex(h => re.test(h) && !(not && not.test(h)));
    const cd = col(/date|start_time|^day$/), ce = col(/exercise/, /type|note|id$/);
    const us = isUS(body.map(r => r[cd]));
    const bad = /target|goal|expend|burn|remaining|unit|duration/;
    const cw = col(/^(weight|body ?weight|body ?mass|scale weight|trend weight)/, bad), cu = col(/weight.*unit/);
    const lbs = r => /lb/.test(cw >= 0 ? H[cw] : '') || (cu >= 0 && /lb/i.test(r[cu]));
    if (ce >= 0) {
      const cr = col(/^reps/);
      for (const r of body) {
        const d = date(r[cd], us), ex = String(r[ce] ?? '').trim(), w = cw < 0 ? 0 : num(r[cw]), n = cr < 0 ? 0 : num(r[cr]);
        if (d && ex && (w || n)) out.lifts.push({ d, ex, w: r1(lbs(r) ? w * LB : w), r: Math.round(n) });
      }
      return out;
    }
    const ck = col(/calories|kcal|energy/, bad), kj = ck >= 0 && /kj/.test(H[ck]), cp = col(/protein/, bad), cc = col(/carb/, bad),
      cf = col(/^(total )?fat/, bad), cm = col(/^(meal|food|name|description)/, bad);
    const by = new Map();
    for (const r of body) {
      const d = date(r[cd], us); if (!d) continue;
      if (cw >= 0 && num(r[cw]) > 0) out.kg[d] = r1(lbs(r) ? num(r[cw]) * LB : num(r[cw]));
      if (ck >= 0 && num(r[ck]) > 0) {
        const n = String(cm >= 0 && r[cm] || 'Day total').trim(), key = d + '|' + n, o = by.get(key) || { d, n, k: 0, p: 0, c: 0, f: 0 };
        o.k += num(r[ck]) / (kj ? 4.184 : 1); if (cp >= 0) o.p += num(r[cp]); if (cc >= 0) o.c += num(r[cc]); if (cf >= 0) o.f += num(r[cf]);
        by.set(key, o);
      }
    }
    out.food = [...by.values()].map(o => ({ ...o, k: Math.round(o.k), p: r1(o.p), c: r1(o.c), f: r1(o.f) }));
    return out;
  }

  // Free-form gym notes, one exercise per line: "Incline smith 80kg 10 reps", "Squat 3x8 100kg", "150 pull-ups"
  function notes(text) {
    const out = empty(); let d = '';
    for (let l of text.split(/\r?\n/)) {
      l = l.replace(/^[\s\-•*☐☑✓]+/, '').trim(); if (!l) continue;
      const dm = l.match(/^(?:mon|tue|wed|thu|fri|sat|sun)?[a-z]*[, ]*(\d.*)$/i), dd = dm && date(dm[1]);
      if (dd) { d = dd; continue; }
      const wm = l.match(/(\d+(?:[.,]\d+)?)\s*(kgs?|jg|lbs?)\b/i);
      let w = wm ? num(wm[1]) * (/lb/i.test(wm[2]) ? LB : 1) : 0, sets = 1, r = 0, rest = wm ? l.replace(wm[0], ' # ') : l, m;
      if ((m = rest.match(/#\s*[x×*]\s*(\d+)(?:\s*[x×*]\s*(\d+))?/i))) { r = +m[1]; sets = +(m[2] || 1); }
      else if ((m = rest.match(/(\d+(?:[.,]\d+)?)\s*[x×*]\s*(\d+)/i))) {
        r = +m[2]; if (wm) sets = num(m[1]); else if (num(m[1]) > 10) w = num(m[1]); else sets = num(m[1]); }
      else if ((m = rest.match(/(\d+)\s*reps?\b/i))) r = +m[1];
      else if (!wm && (m = l.match(/^(\d+)\s+([a-z].*)$/i))) { out.lifts.push({ d, ex: cap(m[2]), w: 0, r: +m[1] }); continue; }
      if (!w && !r) continue;
      const ex = rest.split(/[#\d]/)[0].replace(/[\s:,\-–@]+$/, '').trim();
      if (ex.length < 2) continue;
      for (let i = 0; i < Math.min(Math.max(sets | 0, 1), 20); i++) out.lifts.push({ d, ex: cap(ex), w: r1(w), r });
    }
    return out;
  }
  const cap = s => s[0].toUpperCase() + s.slice(1);

  // Apple Health export.xml, fed in pieces because the file can be hundreds of MB
  function health() {
    const kg = {}, food = {}; let buf = '', nested = false;
    const re = /<Correlation\b|<\/Correlation>|<Record type="HKQuantityTypeIdentifier(BodyMass|DietaryEnergyConsumed|DietaryProtein|DietaryCarbohydrates|DietaryFatTotal)"([^>]*)>/g;
    return {
      push(t) {
        buf += t; const end = buf.lastIndexOf('>') + 1; const part = buf.slice(0, end); buf = buf.slice(end);
        for (const m of part.matchAll(re)) {
          if (!m[1]) { nested = m[0][1] !== '/'; continue; }
          if (nested) continue; // records inside a correlation are repeated at the top level
          const at = n => (m[2].match(new RegExp('\\b' + n + '="([^"]*)"')) || [])[1] || '';
          const d = at('startDate').slice(0, 10), v = num(at('value')), u = at('unit'); if (!d || !v) continue;
          if (m[1] === 'BodyMass') { kg[d] = r1(/lb/.test(u) ? v * LB : v); continue; }
          const o = food[d] ||= { d, n: 'Day total', k: 0, p: 0, c: 0, f: 0 };
          o[{ DietaryEnergyConsumed: 'k', DietaryProtein: 'p', DietaryCarbohydrates: 'c', DietaryFatTotal: 'f' }[m[1]]] += u === 'kJ' ? v / 4.184 : v;
        }
      },
      done: () => ({ lifts: [], kg, food: Object.values(food).map(o => ({ ...o, k: Math.round(o.k), p: r1(o.p), c: r1(o.c), f: r1(o.f) })) })
    };
  }
  return { iso, num, r1, date, csv, table, notes, health, empty };
})();
if (typeof module !== 'undefined') module.exports = Parse;
