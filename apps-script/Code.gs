/**
 * Dienstplan Anästhesie – Erweiterung für Google Sheets
 * -------------------------------------------------------
 * Einfügen über: Erweiterungen → Apps Script → Inhalt von Code.gs ersetzen,
 * zusätzlich eine HTML-Datei „Seitenleiste“ anlegen (Inhalt aus Seitenleiste.html).
 * Danach Tabelle neu laden → Menü „Dienstplan“ → „Ersteinrichtung“.
 *
 * Blätter:
 *   Team          – alle Personen (Position, Zeiträume, Urlaub …). Nur hier neue Kolleg:innen eintragen.
 *   Kürzel        – alle Kürzel mit Kategorie, „abwesend“, BD-Dauer, Überstunden ±, Farbe.
 *   Einstellungen – OP-Säle, Leute draußen, Dienst-Kürzel.
 *   „Januar 2027“ usw. – ein Blatt pro Monat (Menü „Neuen Monat anlegen“).
 *
 * Einträge in Personenspalten:
 *   fest:     U, FB, 21, d …
 *   Wunsch:   U?  (gewünscht)   U!  (unbedingt)   +D / +D! (Dienst gewünscht)   -D / -D! (kein Dienst)
 */

/* ===================== Grundeinstellungen ===================== */
const MONATE = ['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember'];
const WT = ['So','Mo','Di','Mi','Do','Fr','Sa'];
const ROW_TITLE = 1, ROW_INFO = 2, ROW_HEAD = 3, ROW_POS = 4, ROW_D1 = 5;
const H = { TAG:'Tag', DATUM:'Datum', A1:'Dienst Anä 1', A2:'Dienst Anä 2', RUF:'Rufdienst', WUN:'Dienstwünsche',
            STAFF:'da / nötig', SAELE:'OP-Säle', NOTE:'Notizen / Termine' };
const NEF_COLS = ['NEF 3','NEF 3 Praktikum','NEF 5','NEF 6'];
const SUMS = ['Dienste','davon Fr/WE/FT','BD-Stunden','Überstd. ± Monat','Stundenkonto Jahr','FZ-Tage offen',
              'Urlaub geplant (Jahr)','Urlaub Rest','FB geplant (Jahr)','FB Rest'];
const ROLES = { CA:'Chefarzt/-ärztin', OA:'Oberarzt/-ärztin', FA:'Facharzt/-ärztin', AA:'Assistenzarzt/-ärztin' };
const TEAM_HEAD = ['Name','Kürzel','Position (CA/OA/FA/AA)','macht keine Dienste','Stellenanteil %','Wunsch Dienste/Monat',
  'Wunsch Fr/WE/FT','Max Dienste/Monat','Max Fr/WE/FT','Urlaub/Jahr','FB-Tage/Jahr','Überstd.-Übertrag',
  'Im Haus (leer = immer; z. B. 01.02.2027-30.04.2027; 01.09.2027-)','Google-Adresse (optional)'];
const CODE_HEAD = ['Kürzel (Zelle einfärben = Farbe im Plan)','Bedeutung','Kategorie','abwesend (zählt nicht zur Besetzung)','BD-Dauer (Std.)','Überstd. ±'];
/** Markierungsfarben wie in der Excel-Legende: Zellen mit diesen Farben lässt das Skript unverändert. */
const DEFAULT_MARKS = [['BD als Freizeitausgleich (FZA)','#cfe2f3'],['BD bezahlt','#d9ead3'],['BD kurzfristig übernommen','#f4cccc'],['Keinen Dienst!','#b7b7b7'],['Änderung','#ffff00']];
const DEFAULT_CODES = [
  ['24','Bereitschaftsdienst WE/Feiertag 24 Std.','Dienst',false,24,8,'#f4a090'],
  ['21','Bereitschaftsdienst 21 Std.','Dienst',false,21,5,'#f8c08a'],
  ['20','Bereitschaftsdienst 20 Std.','Dienst',false,20,4,'#fbd98f'],
  ['16','Bereitschaftsdienst 16 Std.','Dienst',false,16,0,'#fbeb9c'],
  ['d','Frei nach Dienst','Frei',true,'',-8,'#b9ecee'],
  ['A','Freizeitausgleich','Frei',true,'',-8,'#a9dcd7'],
  ['X','Kein Dienst','Frei',true,'',0,'#dddddd'],
  ['T','Teilzeit frei','Frei',true,'',0,'#d4d8ea'],
  ['U','Urlaub','Urlaub',true,'',0,'#b9c2ff'],
  ['FB','Fortbildung (Arbeitszeit)','Fortbildung',true,'',0,'#ddcdff'],
  ['FO','Fortbildung ohne FB-Tag','Fortbildung',true,'',0,'#cfc2ef'],
  ['K','Krank','Krank',true,'',0,'#ffc2cd'],
  ['EZ','Elternzeit','Abwesend',true,'',0,'#ddd4ec'],
  ['EXT','Externer Einsatz / Rotation','Abwesend',true,'',0,'#b5e2cd'],
  ['NA','Notarzt extern','Notarzt',true,'',0,'#c3e6c5'],
  ['N12','Notarzt 12 Std.','Notarzt',true,'',4,'#b0dcb2'],
  ['N24','Notarzt 24 Std.','Notarzt',true,'',8,'#9fd4a3'],
  ['NAP','Notarztpraktikum','Notarzt',true,'',0,'#dbefc4'],
  ['RD','Rettungsdienst','Notarzt',true,'',0,'#bde4dc'],
  ['+D','Wunsch: Dienst','Wunsch',false,'',0,'#fff2a8'],
  ['-D','Wunsch: kein Dienst','Wunsch',false,'',0,'#ffd5c7']
];
const CATS = ['Dienst','Frei','Urlaub','Fortbildung','Krank','Abwesend','Notarzt','Sonstiges','Wunsch'];
const COL_SUG = '#fff4b3', COL_NEED = '#ffd6d6', COL_WE = '#eef0f6', COL_OFF = '#e9e9e9', COL_OK = '#c8efd9', COL_MID = '#ffe0b0', COL_BAD = '#ffc4c4';

/* ===================== Reine Logik (ohne Google-Dienste) ===================== */
function pad_(n) { return String(n).padStart(2, '0'); }
function dim_(y, m) { return new Date(y, m + 1, 0).getDate(); }
function iso_(d) { return d.getFullYear() + '-' + pad_(d.getMonth() + 1) + '-' + pad_(d.getDate()); }

const HOL_CACHE_ = {};
function holidays_(y) {
  if (HOL_CACHE_[y]) return HOL_CACHE_[y];
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25),
        g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4,
        l = (32 + 2 * e + 2 * i - h - k) % 7, mm = Math.floor((a + 11 * h + 22 * l) / 451),
        mo = Math.floor((h + l - 7 * mm + 114) / 31) - 1, da = ((h + l - 7 * mm + 114) % 31) + 1;
  const r = {}, add = (t, n) => { r[t.getMonth() + '-' + t.getDate()] = n; }, o = n => new Date(y, mo, da + n);
  add(new Date(y,0,1),'Neujahr'); add(o(-2),'Karfreitag'); add(o(1),'Ostermontag'); add(new Date(y,4,1),'Tag der Arbeit');
  add(o(39),'Christi Himmelfahrt'); add(o(50),'Pfingstmontag'); add(o(60),'Fronleichnam'); add(new Date(y,9,3),'Tag der Dt. Einheit');
  add(new Date(y,10,1),'Allerheiligen'); add(new Date(y,11,25),'1. Weihnachtstag'); add(new Date(y,11,26),'2. Weihnachtstag');
  return HOL_CACHE_[y] = r;
}
function dayInfo_(y, m, d) {
  const w = new Date(y, m, d).getDay(), ft = holidays_(y)[m + '-' + d] || '', we = w === 0 || w === 6;
  return { w, we, ft, wk: !we && !ft, heavy: we || !!ft || w === 5 };
}
function parseDate_(s) {
  const t = String(s || '').trim().match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);
  if (!t) return null;
  const y = +t[3] < 100 ? 2000 + +t[3] : +t[3];
  return new Date(y, +t[2] - 1, +t[1]);
}
/** "01.02.2027-30.04.2027; 01.09.2027-" → [{von,bis}] */
function parsePeriods_(v) {
  if (v instanceof Date) return [{ von: v, bis: null }];
  return String(v || '').split(/[;\n]/).map(s => s.trim()).filter(Boolean).map(s => {
    const [a, b] = s.split(/\s*[-–]\s*/);
    return { von: parseDate_(a), bis: parseDate_(b) };
  }).filter(r => r.von || r.bis);
}
function isActive_(p, date) {
  if (!p || !p.per || !p.per.length) return true;
  const t = iso_(date);
  return p.per.some(r => (!r.von || t >= iso_(r.von)) && (!r.bis || t <= iso_(r.bis)));
}
function activeInMonth_(p, y, m) {
  if (!p.per || !p.per.length) return true;
  for (let d = 1; d <= dim_(y, m); d++) if (isActive_(p, new Date(y, m, d))) return true;
  return false;
}
/** Wert einer Personenzelle zerlegen: {code, wish:''|'w'|'!'} */
function parseVal_(v, codes) {
  const s = String(v == null ? '' : v).trim();
  if (!s) return { code: '', wish: '' };
  if (codes[s]) return { code: s, wish: codes[s].cat === 'Wunsch' ? 'w' : '' };
  const last = s.slice(-1), base = s.slice(0, -1).trim();
  if ((last === '?' || last === '!') && codes[base]) return { code: base, wish: last === '!' ? '!' : 'w' };
  return { code: s, wish: '', unknown: true };
}
function isAbsent_(v, codes) {
  const p = parseVal_(v, codes);
  return !!p.code && !p.wish && !!codes[p.code] && codes[p.code].abw;
}
function isBd_(v, codes) { const p = parseVal_(v, codes); return !p.wish && codes[p.code] && codes[p.code].cat === 'Dienst'; }
function canSlot_(p, slot) {
  if (!p) return false;
  if (slot === 'ruf') return p.role === 'CA';
  if (p.nd || p.role === 'CA') return false;
  if (slot === 'a1') return p.role === 'OA' || p.role === 'FA';
  return ['OA', 'FA', 'AA'].includes(p.role);
}
/** Rufdienst nötig, wenn Dienst besetzt ist, aber kein Oberarzt dabei. Freitext (extern) in Anä 1 zählt wie OA. */
function needRuf_(a1, a2, byName) {
  a1 = String(a1 || '').trim(); a2 = String(a2 || '').trim();
  if (!a1 && !a2) return false;
  const ok = (a1 && (byName[a1] ? byName[a1].role === 'OA' : true)) || (a2 && byName[a2] && byName[a2].role === 'OA');
  return !ok;
}
function fz_(h) { return (h < 0 ? -1 : 1) * Math.floor(Math.abs(h) / 8 + 0.5); }

/* ===================== Monatsmodell ===================== */
/**
 * Modell eines Monatsblatts. v[r][c-1] = Wert der Tageszeile r (0-basiert), Spalte c (1-basiert).
 * notes[r][c-1] nur für Dienstspalten genutzt („Vorschlag“).
 */
function makeModel_(y, m, head, roles, values, notes, cfg) {
  const idx = name => head.indexOf(name) + 1;
  const cols = { tag: idx(H.TAG), datum: idx(H.DATUM), a1: idx(H.A1), a2: idx(H.A2), ruf: idx(H.RUF), wun: idx(H.WUN),
                 staff: idx(H.STAFF), saele: idx(H.SAELE), note: idx(H.NOTE),
                 nef: NEF_COLS.map(idx).filter(c => c > 0) };
  const pcols = [];
  for (let c = cols.wun + 1; c < cols.staff; c++) {
    const name = String(head[c - 1] || '').trim();
    if (!name) continue;
    const p = cfg.byName[name] || { name, k: name.slice(0, 3), role: String(roles[c - 1] || 'AA').trim() || 'AA', per: [], unknown: true };
    pcols.push({ col: c, name, p });
  }
  return { y, m, days: values.length, cols, pcols, v: values, notes, cfg, changed: {} };
}
function mget_(M, r, c) { return r >= 0 && r < M.days && c > 0 ? M.v[r][c - 1] : ''; }
function mset_(M, r, c, val) { if (r < 0 || r >= M.days || c <= 0) return; M.v[r][c - 1] = val; M.changed[r + ',' + c] = true; }
function pcolOf_(M, name) { const x = M.pcols.find(q => q.name === String(name || '').trim()); return x ? x.col : 0; }
function bdCodeFor_(M, r) { const i = dayInfo_(M.y, M.m, r + 1); return String((i.we || i.ft) ? M.cfg.set.bdWE : M.cfg.set.bdWT); }

/** Person in Dienstspalte eintragen (Kürzel im Personenfeld + „d“ am Folgetag). */
function placeName_(M, r, slotCol, name, code) {
  const pc = pcolOf_(M, name);
  mset_(M, r, slotCol, name);
  if (!pc) return;
  mset_(M, r, pc, code || bdCodeFor_(M, r));
  if (r + 1 < M.days && !String(mget_(M, r + 1, pc)).trim()) mset_(M, r + 1, pc, 'd');
}
/** Person aus Dienstspalte entfernen (inkl. Dienst-Kürzel und „d“ am Folgetag). */
function removeName_(M, r, slotCol, name) {
  const pc = pcolOf_(M, name);
  mset_(M, r, slotCol, '');
  if (M.notes) M.notes[r][slotCol - 1] = '';
  if (!pc) return;
  if (isBd_(mget_(M, r, pc), M.cfg.codes)) mset_(M, r, pc, '');
  if (String(mget_(M, r + 1, pc)).trim() === 'd') mset_(M, r + 1, pc, '');
}
/**
 * Dienst-Kürzel wurde in einer Personenspalte eingetragen → passende Dienstspalte wählen.
 * OA → Anä 1 (sonst Anä 2) · FA → Anä 2 (sonst Anä 1) · AA → Anä 2.
 * Ist der passende Platz von jemandem belegt, der auch den anderen Platz kann, rückt diese Person um.
 * Rückgabe: '' oder Hinweistext.
 */
function autoSlot_(M, r, name, code) {
  const p = M.cfg.byName[name] || (M.pcols.find(q => q.name === name) || {}).p;
  if (!p) return '';
  const a1 = M.cols.a1, a2 = M.cols.a2;
  if ([a1, a2].some(c => String(mget_(M, r, c)).trim() === name)) return '';
  const order = p.role === 'OA' ? [['a1', a1], ['a2', a2]] : [['a2', a2], ['a1', a1]];
  for (const [s, c] of order) if (canSlot_(p, s) && !String(mget_(M, r, c)).trim()) { placeName_(M, r, c, name, code); return ''; }
  for (const [s, c] of order) {
    if (!canSlot_(p, s)) continue;
    const occ = String(mget_(M, r, c)).trim(), q = M.cfg.byName[occ];
    const other = c === a1 ? ['a2', a2] : ['a1', a1];
    if (q && canSlot_(q, other[0]) && !String(mget_(M, r, other[1])).trim()) {
      mset_(M, r, other[1], occ); mset_(M, r, c, '');
      placeName_(M, r, c, name, code);
      return occ + ' ist in ' + (other[0] === 'a1' ? H.A1 : H.A2) + ' gewechselt.';
    }
  }
  return 'Kein passender Dienstplatz frei für ' + name + ' – nur das Kürzel wurde eingetragen.';
}

/** Statistik eines Monats pro Personenname. */
function monthStats_(M) {
  const codes = M.cfg.codes, st = {};
  M.pcols.forEach(q => st[q.name] = { bd: 0, we: 0, bdh: 0, h: 0, u: 0, fb: 0, ruf: 0 });
  for (let r = 0; r < M.days; r++) {
    const i = dayInfo_(M.y, M.m, r + 1);
    [M.cols.a1, M.cols.a2].forEach(c => { const n = String(mget_(M, r, c)).trim(); if (st[n]) { st[n].bd++; if (i.heavy) st[n].we++; } });
    const rn = String(mget_(M, r, M.cols.ruf)).trim(); if (st[rn]) st[rn].ruf++;
    M.pcols.forEach(q => {
      const pv = parseVal_(mget_(M, r, q.col), codes); if (!pv.code || pv.wish) return;
      const c = codes[pv.code]; if (!c) return;
      if (c.cat === 'Dienst') st[q.name].bdh += +c.dur || 0;
      const h = +c.h || 0; if (h >= 0 || i.wk) st[q.name].h += h;
      if (c.cat === 'Urlaub' && i.wk) st[q.name].u++;
      if (pv.code === 'FB' && i.wk) st[q.name].fb++;
    });
  }
  return st;
}
/** Besetzung eines Werktags: {n, need, diff} oder null */
function staffing_(M, r) {
  const i = dayInfo_(M.y, M.m, r + 1); if (!i.wk) return null;
  const date = new Date(M.y, M.m, r + 1), codes = M.cfg.codes;
  const sa = String(mget_(M, r, M.cols.saele)).trim() === '' ? +M.cfg.set.saele : +mget_(M, r, M.cols.saele);
  let n = 0, chefAbs = false;
  M.pcols.forEach(q => {
    if (!isActive_(q.p, date)) return;
    const abs = isAbsent_(mget_(M, r, q.col), codes);
    if (q.p.role === 'CA') { if (abs) chefAbs = true; return; }
    if (!abs) n++;
  });
  const need = sa + (+M.cfg.set.aussen) + (chefAbs ? 1 : 0);
  return { n, need, diff: n - need };
}
/** Dienste vorschlagen (nur leere Felder). */
function suggest_(M, prevLast, nextFirst) {
  const codes = M.cfg.codes, st = monthStats_(M), last = {}; let cnt = 0, miss = 0;
  M.pcols.forEach(q => { last[q.name] = -9; for (let r = 0; r < M.days; r++) if ([M.cols.a1, M.cols.a2].some(c => String(mget_(M, r, c)).trim() === q.name)) last[q.name] = r; });
  const onDuty = (r, name) => r >= 0 && r < M.days ? [M.cols.a1, M.cols.a2].some(c => String(mget_(M, r, c)).trim() === name) : (r < 0 ? (prevLast || []).includes(name) : false);
  for (let r = 0; r < M.days; r++) {
    const i = dayInfo_(M.y, M.m, r + 1), date = new Date(M.y, M.m, r + 1);
    for (const [slot, c] of [['a1', M.cols.a1], ['a2', M.cols.a2]]) {
      if (String(mget_(M, r, c)).trim()) continue;
      let best = null, bs = -1e9;
      for (const q of M.pcols) {
        const p = q.p; if (!canSlot_(p, slot) || !isActive_(p, date)) continue;
        const pv = parseVal_(mget_(M, r, q.col), codes);
        if (pv.code && !(pv.wish && pv.code === '+D')) continue;            // Feld schon belegt (Ausnahme: Dienstwunsch)
        if ([M.cols.a1, M.cols.a2, M.cols.ruf].some(cc => String(mget_(M, r, cc)).trim() === q.name)) continue;
        if (onDuty(r - 1, q.name)) continue;
        const nx = r + 1 < M.days ? String(mget_(M, r + 1, q.col)).trim() : String((nextFirst || {})[q.name] || '').trim();
        if (nx && nx !== 'd' && !parseVal_(nx, codes).wish) continue;      // Folgetag schon fest verplant
        const nxp = parseVal_(nx, codes); if (nxp.wish === '!' && nxp.code !== '+D') continue;
        const s = st[q.name]; if (p.mx && s.bd >= p.mx) continue; if (i.heavy && p.mxWE && s.we >= p.mxWE) continue;
        let sc = ((+p.wu || 0) - s.bd) * 10 + (i.heavy ? ((+p.wuWE || 0) - s.we) * 12 : 0) + Math.min(r - last[q.name], 10) + Math.random();
        if (slot === 'a2' && p.role === 'OA') sc -= 40;
        if (slot === 'a1' && p.role === 'FA') sc -= 15;
        if (slot === 'a2' && p.role === 'FA') sc -= 5;
        if (pv.code === '+D') sc += 100 + (pv.wish === '!' ? 60 : 0);
        if (sc > bs) { bs = sc; best = q; }
      }
      if (best) {
        placeName_(M, r, c, best.name); if (M.notes) M.notes[r][c - 1] = 'Vorschlag';
        const s = st[best.name]; s.bd++; if (i.heavy) s.we++; last[best.name] = r; cnt++;
      } else miss++;
    }
    if (needRuf_(mget_(M, r, M.cols.a1), mget_(M, r, M.cols.a2), M.cfg.byName) && !String(mget_(M, r, M.cols.ruf)).trim()) {
      const chef = M.pcols.find(q => q.p.role === 'CA' && isActive_(q.p, date) && !isAbsent_(mget_(M, r, q.col), codes));
      if (chef) { mset_(M, r, M.cols.ruf, chef.name); if (M.notes) M.notes[r][M.cols.ruf - 1] = 'Vorschlag'; cnt++; } else miss++;
    }
  }
  return { cnt, miss };
}
/** Prüfliste */
function check_(M, prevLast) {
  const out = [], codes = M.cfg.codes, st = monthStats_(M), by = M.cfg.byName;
  for (let r = 0; r < M.days; r++) {
    const d = r + 1, date = new Date(M.y, M.m, d), a1 = String(mget_(M, r, M.cols.a1)).trim(), a2 = String(mget_(M, r, M.cols.a2)).trim(), ruf = String(mget_(M, r, M.cols.ruf)).trim();
    if (!a1) out.push(d + '.: ' + H.A1 + ' offen');
    if (!a2) out.push(d + '.: ' + H.A2 + ' offen');
    if (needRuf_(a1, a2, by) && !ruf) out.push(d + '.: Rufdienst nötig (kein Oberarzt im Dienst)');
    if (a1 && by[a1] && !canSlot_(by[a1], 'a1')) out.push(d + '.: ' + a1 + ' (' + by[a1].role + ') darf nicht ' + H.A1 + ' machen');
    if (a2 && by[a2] && !canSlot_(by[a2], 'a2')) out.push(d + '.: ' + a2 + ' (' + by[a2].role + ') darf nicht ' + H.A2 + ' machen');
    if (a1 && a1 === a2) out.push(d + '.: ' + a1 + ' doppelt eingeteilt');
    [a1, a2].filter(Boolean).forEach(n => {
      const pc = pcolOf_(M, n); if (!pc) return;
      const v = mget_(M, r, pc);
      if (!isActive_(by[n], date)) out.push(d + '.: ' + n + ' im Dienst, ist aber nicht im Haus');
      if (v && !isBd_(v, codes)) out.push(d + '.: ' + n + ' im Dienst, hat aber „' + v + '“ eingetragen');
      const prev = r === 0 ? (prevLast || []).includes(n) : [M.cols.a1, M.cols.a2].some(c => String(mget_(M, r - 1, c)).trim() === n);
      if (prev) out.push(d + '.: ' + n + ' hatte schon am Vortag Dienst');
    });
    const sf = staffing_(M, r); if (sf && sf.diff < 0) out.push(d + '.: nur ' + sf.n + ' von ' + sf.need + ' Leuten da');
    M.pcols.forEach(q => {
      const pv = parseVal_(mget_(M, r, q.col), codes);
      if (pv.unknown) out.push(d + '.: unbekanntes Kürzel „' + pv.code + '“ bei ' + q.name);
      else if (pv.wish === '!' && pv.code === '+D' && ![a1, a2].includes(q.name)) out.push(d + '.: ' + q.name + ' wünscht unbedingt Dienst');
    });
  }
  M.pcols.forEach(q => {
    const s = st[q.name], p = q.p;
    if (p.mx && s.bd > p.mx) out.push(q.name + ': ' + s.bd + ' Dienste (Höchstzahl ' + p.mx + ')');
    if (p.mxWE && s.we > p.mxWE) out.push(q.name + ': ' + s.we + ' Fr/WE/FT-Dienste (Höchstzahl ' + p.mxWE + ')');
    if (q.p.unknown) out.push(q.name + ' steht nicht im Blatt „Team“');
  });
  return out;
}

/* ===================== Google-Sheets-Teil ===================== */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Dienstplan')
    .addItem('Ich bin …', 'menuIchBin')
    .addItem('Zu meiner Spalte springen', 'menuZuMir')
    .addItem('Meine Wünsche (Seitenleiste)', 'menuSeitenleiste')
    .addSeparator()
    .addItem('Neuen Monat anlegen', 'menuNeuerMonat')
    .addItem('Neue Personen in diesen Monat übernehmen', 'menuPersonenNachtragen')
    .addItem('Plan prüfen', 'menuPruefen')
    .addItem('Dienste vorschlagen', 'menuVorschlagen')
    .addItem('Vorschläge übernehmen', 'menuVorschlaegeOk')
    .addItem('Vorschläge verwerfen', 'menuVorschlaegeWeg')
    .addItem('Wünsche übernehmen (? und ! entfernen)', 'menuWuenscheOk')
    .addItem('Auswertung aktualisieren', 'menuAuswertung')
    .addSeparator()
    .addItem('Ersteinrichtung', 'menuSetup')
    .addToUi();
  try { jumpToMe_(true); } catch (e) { /* beim Öffnen ohne Freigabe nicht möglich – kein Problem */ }
}

function cfg_() {
  const ss = SpreadsheetApp.getActive();
  const codes = {};
  const cs = ss.getSheetByName('Kürzel');
  const cv = cs ? cs.getDataRange().getValues().slice(1) : DEFAULT_CODES;
  const cb = cs && cv.length ? cs.getRange(2, 1, cv.length, 1).getBackgrounds().map(x => x[0]) : DEFAULT_CODES.map(r => r[6]);
  cv.forEach((r, i) => { const k = String(r[0]).trim(); if (k) codes[k] = { k, l: r[1], cat: String(r[2] || 'Sonstiges').trim(), abw: r[3] === true || String(r[3]).toLowerCase() === 'ja' || String(r[3]).toUpperCase() === 'TRUE', dur: r[4], h: r[5], col: cb[i] || '#ffffff' }; });
  const marks = [], fs = ss.getSheetByName('Farben');
  if (fs && fs.getLastRow() > 1) { const n = fs.getLastRow() - 1; const t = fs.getRange(2, 1, n, 1).getValues(), b = fs.getRange(2, 1, n, 1).getBackgrounds(); t.forEach((x, i) => { if (String(x[0]).trim() && b[i][0] !== '#ffffff') marks.push({ l: String(x[0]), col: b[i][0].toLowerCase() }); }); }
  else DEFAULT_MARKS.forEach(x => marks.push({ l: x[0], col: x[1] }));
  const set = { saele: 4, aussen: 3, bdWT: '21', bdWE: '24' };
  const es = ss.getSheetByName('Einstellungen');
  if (es) es.getDataRange().getValues().forEach(r => {
    const l = String(r[0]); if (/Säle/.test(l)) set.saele = +r[1] || 0; else if (/draußen/.test(l)) set.aussen = +r[1] || 0;
    else if (/Mo–Fr|Mo-Fr/.test(l)) set.bdWT = String(r[1]); else if (/WE/.test(l)) set.bdWE = String(r[1]);
  });
  const team = [], byName = {};
  const ts = ss.getSheetByName('Team');
  if (ts) ts.getDataRange().getValues().slice(1).forEach(r => {
    const name = String(r[0]).trim(); if (!name) return;
    const role = (String(r[2]).toUpperCase().match(/CA|OA|FA|AA/) || ['AA'])[0];
    const p = { name, k: String(r[1] || name.slice(0, 3)).trim(), role, nd: r[3] === true, an: +r[4] || 100, wu: +r[5] || 0, wuWE: +r[6] || 0,
                mx: +r[7] || 0, mxWE: +r[8] || 0, ur: r[9] === '' ? 31 : +r[9], fb: r[10] === '' ? 5 : +r[10], ue: +r[11] || 0,
                per: parsePeriods_(r[12]), mail: String(r[13] || '').trim().toLowerCase() };
    team.push(p); byName[name] = p;
  });
  return { codes, set, team, byName, marks, markSet: new Set(marks.map(x => x.col)) };
}

function monthSheets_() {
  const re = new RegExp('^(' + MONATE.join('|') + ') (\\d{4})$');
  return SpreadsheetApp.getActive().getSheets().map(sh => { const t = sh.getName().match(re); return t ? { sh, y: +t[2], m: MONATE.indexOf(t[1]) } : null; })
    .filter(Boolean).sort((a, b) => a.y - b.y || a.m - b.m);
}
function findMonth_(y, m) { const n = norm_(y, m); return SpreadsheetApp.getActive().getSheetByName(MONATE[n.m] + ' ' + n.y); }
function norm_(y, m) { const t = new Date(y, m, 1); return { y: t.getFullYear(), m: t.getMonth() }; }
function ymOf_(sh) { const t = sh.getName().match(new RegExp('^(' + MONATE.join('|') + ') (\\d{4})$')); return t ? { y: +t[2], m: MONATE.indexOf(t[1]) } : null; }

function load_(sh, cfg) {
  const ym = ymOf_(sh); if (!ym) return null;
  const lastCol = sh.getLastColumn(), days = dim_(ym.y, ym.m);
  const head = sh.getRange(ROW_HEAD, 1, 1, lastCol).getValues()[0].map(String);
  const roles = sh.getRange(ROW_POS, 1, 1, lastCol).getValues()[0];
  const rng = sh.getRange(ROW_D1, 1, days, lastCol);
  const M = makeModel_(ym.y, ym.m, head, roles, rng.getValues(), rng.getNotes(), cfg);
  M.sh = sh; M.lastCol = lastCol;
  return M;
}
function neighbours_(M, cfg) {
  const prev = findMonth_(M.y, M.m - 1), next = findMonth_(M.y, M.m + 1), prevLast = [], nextFirst = {};
  if (prev) { const P = load_(prev, cfg); if (P) [P.cols.a1, P.cols.a2].forEach(c => { const n = String(mget_(P, P.days - 1, c)).trim(); if (n) prevLast.push(n); }); }
  if (next) { const N = load_(next, cfg); if (N) N.pcols.forEach(q => nextFirst[q.name] = mget_(N, 0, q.col)); }
  return { prevLast, nextFirst };
}

/** Werte + Farben des ganzen Monats schreiben (für Menüfunktionen). */
function writeAll_(M) {
  const sh = M.sh, codes = M.cfg.codes, by = M.cfg.byName;
  for (let r = 0; r < M.days; r++) {
    const a1 = mget_(M, r, M.cols.a1), a2 = mget_(M, r, M.cols.a2);
    const wishers = M.pcols.filter(q => parseVal_(mget_(M, r, q.col), codes).code === '+D').map(q => q.p.k || q.name);
    M.v[r][M.cols.wun - 1] = wishers.join(', ');
    const sf = staffing_(M, r); M.v[r][M.cols.staff - 1] = sf ? sf.n + ' / ' + sf.need : '';
    if (needRuf_(a1, a2, by) && !String(mget_(M, r, M.cols.ruf)).trim()) M.notes[r][M.cols.ruf - 1] = 'Rufdienst nötig (kein Oberarzt im Dienst)';
    else if (M.notes[r][M.cols.ruf - 1] && M.notes[r][M.cols.ruf - 1] !== 'Vorschlag') M.notes[r][M.cols.ruf - 1] = '';
  }
  const rng = sh.getRange(ROW_D1, 1, M.days, M.lastCol);
  rng.setValues(M.v);
  rng.setNotes(M.notes);
  paint_(M, 0, M.days);
}
/** Farben für Zeilen r0..r1-1 */
function paint_(M, r0, r1) {
  const codes = M.cfg.codes, by = M.cfg.byName, bg = [], fs = [], keep = M.cfg.markSet || new Set();
  const cur = r1 > r0 ? M.sh.getRange(ROW_D1 + r0, 1, r1 - r0, M.lastCol).getBackgrounds() : [];
  for (let r = r0; r < r1; r++) {
    const i = dayInfo_(M.y, M.m, r + 1), date = new Date(M.y, M.m, r + 1), rb = [], rf = [];
    const base = (i.we || i.ft) ? COL_WE : '#ffffff';
    for (let c = 1; c <= M.lastCol; c++) { rb.push(base); rf.push('normal'); }
    M.pcols.forEach(q => {
      const v = mget_(M, r, q.col), pv = parseVal_(v, codes), cd = codes[pv.code];
      if (cd && pv.code) { rb[q.col - 1] = pv.wish ? tint_(cd.col) : cd.col; if (pv.wish) rf[q.col - 1] = 'italic'; }
      else if (!String(v).trim() && !isActive_(q.p, date)) rb[q.col - 1] = COL_OFF;
    });
    [M.cols.a1, M.cols.a2, M.cols.ruf].forEach(c => {
      const n = M.notes[r][c - 1];
      if (n === 'Vorschlag') { rb[c - 1] = COL_SUG; rf[c - 1] = 'italic'; }
      else if (c !== M.cols.ruf && !String(mget_(M, r, c)).trim()) rb[c - 1] = COL_NEED;
      else if (c === M.cols.ruf && /nötig/.test(n || '')) rb[c - 1] = COL_NEED;
    });
    const sf = staffing_(M, r);
    if (sf) rb[M.cols.staff - 1] = sf.diff >= 0 ? COL_OK : sf.diff === -1 ? COL_MID : COL_BAD;
    // Von Hand gesetzte Markierungsfarben (Blatt „Farben“) bleiben erhalten
    (cur[r - r0] || []).forEach((b, c) => { if (keep.has(String(b).toLowerCase()) && c + 1 !== M.cols.staff) rb[c] = b; });
    bg.push(rb); fs.push(rf);
  }
  if (!bg.length) return;
  const rng = M.sh.getRange(ROW_D1 + r0, 1, r1 - r0, M.lastCol);
  rng.setBackgrounds(bg); rng.setFontStyles(fs);
}
function tint_(hex) {
  const h = String(hex).replace('#', ''); if (h.length !== 6) return '#ffffff';
  const mix = i => Math.round(parseInt(h.substr(i, 2), 16) * 0.45 + 255 * 0.55).toString(16).padStart(2, '0');
  return '#' + mix(0) + mix(2) + mix(4);
}

/* ---------- Automatik beim Eintragen (einfacher Trigger) ---------- */
function onEdit(e) {
  try {
    const sh = e.range.getSheet(), ym = ymOf_(sh); if (!ym) return;
    const r0 = e.range.getRow() - ROW_D1, rows = e.range.getNumRows(), c0 = e.range.getColumn(), ncol = e.range.getNumColumns();
    if (r0 + rows <= 0) return;
    const cfg = cfg_(), M = load_(sh, cfg), msgs = [];
    const single = rows === 1 && ncol === 1 && r0 >= 0;
    if (single) {
      const r = r0, c = c0, nv = String(e.value == null ? '' : e.value).trim(), ov = String(e.oldValue == null ? '' : e.oldValue).trim();
      const pc = M.pcols.find(q => q.col === c);
      if (pc) {
        if (isBd_(nv, cfg.codes)) { const t = autoSlot_(M, r, pc.name, nv); if (t) msgs.push(t); if (r + 1 < M.days && !String(mget_(M, r + 1, c)).trim()) mset_(M, r + 1, c, 'd'); }
        else if (isBd_(ov, cfg.codes)) {
          [M.cols.a1, M.cols.a2].forEach(sc => { if (String(mget_(M, r, sc)).trim() === pc.name) { mset_(M, r, sc, ''); M.notes[r][sc - 1] = ''; } });
          if (String(mget_(M, r + 1, c)).trim() === 'd') mset_(M, r + 1, c, '');
        }
      } else if (c === M.cols.a1 || c === M.cols.a2) {
        if (ov && ov !== nv) { const opc = pcolOf_(M, ov); if (opc) { if (isBd_(mget_(M, r, opc), cfg.codes)) mset_(M, r, opc, ''); if (String(mget_(M, r + 1, opc)).trim() === 'd') mset_(M, r + 1, opc, ''); } }
        M.notes[r][c - 1] = '';
        if (nv) {
          const p = cfg.byName[nv];
          if (p && !canSlot_(p, c === M.cols.a1 ? 'a1' : 'a2')) msgs.push(nv + ' (' + p.role + ') darf diesen Dienst laut Regel nicht machen.');
          const npc = pcolOf_(M, nv);
          if (npc) {
            const cur = parseVal_(mget_(M, r, npc), cfg.codes);
            if (cur.code === '-D') msgs.push(nv + ' hatte „kein Dienst“ gewünscht.');
            if (!isBd_(mget_(M, r, npc), cfg.codes)) mset_(M, r, npc, bdCodeFor_(M, r));
            if (r + 1 < M.days && !String(mget_(M, r + 1, npc)).trim()) mset_(M, r + 1, npc, 'd');
          }
        }
      } else if (c === M.cols.ruf) { M.notes[r][c - 1] = ''; }
    }
    // geänderte Zellen schreiben
    Object.keys(M.changed).forEach(k => { const [r, c] = k.split(',').map(Number); sh.getRange(ROW_D1 + r, c).setValue(M.v[r][c - 1]); });
    // betroffene Zeilen neu berechnen (Wünsche, Besetzung, Rufdienst, Farben)
    const rs = Math.max(0, r0 - 1), re = Math.min(M.days, r0 + rows + 1);
    for (let r = rs; r < re; r++) {
      const wishers = M.pcols.filter(q => parseVal_(mget_(M, r, q.col), cfg.codes).code === '+D').map(q => q.p.k || q.name).join(', ');
      const sf = staffing_(M, r);
      sh.getRange(ROW_D1 + r, M.cols.wun).setValue(wishers);
      sh.getRange(ROW_D1 + r, M.cols.staff).setValue(sf ? sf.n + ' / ' + sf.need : '');
      const need = needRuf_(mget_(M, r, M.cols.a1), mget_(M, r, M.cols.a2), cfg.byName) && !String(mget_(M, r, M.cols.ruf)).trim();
      const rn = M.notes[r][M.cols.ruf - 1];
      if (need) M.notes[r][M.cols.ruf - 1] = 'Rufdienst nötig (kein Oberarzt im Dienst)'; else if (rn && rn !== 'Vorschlag') M.notes[r][M.cols.ruf - 1] = '';
      sh.getRange(ROW_D1 + r, M.cols.a1, 1, 3).setNotes([[M.notes[r][M.cols.a1 - 1], M.notes[r][M.cols.a2 - 1], M.notes[r][M.cols.ruf - 1]]]);
    }
    paint_(M, rs, re);
    if (msgs.length) e.source.toast(msgs.join(' '), 'Dienstplan', 6);
  } catch (err) { console.error(err); }
}

/* ---------- Menüfunktionen ---------- */
function activeMonth_() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (!ymOf_(sh)) { SpreadsheetApp.getUi().alert('Bitte zuerst ein Monatsblatt öffnen (z. B. „Januar 2027“).'); return null; }
  return sh;
}
function menuPruefen() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg), nb = neighbours_(M, cfg);
  writeAll_(M); writeSums_(M, cfg);
  const list = check_(M, nb.prevLast);
  showList_('Plan prüfen – ' + sh.getName(), list.length ? list : ['Keine Konflikte gefunden.']);
}
function menuVorschlagen() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg), nb = neighbours_(M, cfg);
  const res = suggest_(M, nb.prevLast, nb.nextFirst);
  writeAll_(M); writeSums_(M, cfg);
  SpreadsheetApp.getUi().alert(res.cnt + ' Dienste vorgeschlagen (gelb markiert).' + (res.miss ? '\n' + res.miss + ' Plätze offen – niemand passend.' : '') +
    '\n\nMenü „Vorschläge übernehmen“ oder „Vorschläge verwerfen“.');
}
function menuVorschlaegeOk() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg); let n = 0;
  for (let r = 0; r < M.days; r++) [M.cols.a1, M.cols.a2, M.cols.ruf].forEach(c => { if (M.notes[r][c - 1] === 'Vorschlag') { M.notes[r][c - 1] = ''; n++; } });
  writeAll_(M); SpreadsheetApp.getActive().toast(n + ' Vorschläge übernommen.', 'Dienstplan');
}
function menuVorschlaegeWeg() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg); let n = 0;
  for (let r = 0; r < M.days; r++) [M.cols.a1, M.cols.a2, M.cols.ruf].forEach(c => {
    if (M.notes[r][c - 1] !== 'Vorschlag') return;
    const name = String(mget_(M, r, c)).trim();
    if (c === M.cols.ruf) { mset_(M, r, c, ''); M.notes[r][c - 1] = ''; } else removeName_(M, r, c, name);
    n++;
  });
  writeAll_(M); writeSums_(M, cfg); SpreadsheetApp.getActive().toast(n + ' Vorschläge verworfen.', 'Dienstplan');
}
function menuWuenscheOk() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg); let n = 0;
  for (let r = 0; r < M.days; r++) M.pcols.forEach(q => {
    const pv = parseVal_(mget_(M, r, q.col), cfg.codes);
    if (pv.wish && pv.code !== '+D' && pv.code !== '-D') { mset_(M, r, q.col, pv.code); n++; }
  });
  writeAll_(M); writeSums_(M, cfg); SpreadsheetApp.getActive().toast(n + ' Wünsche fest übernommen.', 'Dienstplan');
}
function menuAuswertung() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg); writeAll_(M); writeSums_(M, cfg);
  SpreadsheetApp.getActive().toast('Auswertung aktualisiert.', 'Dienstplan');
}

/** Summenzeilen unter dem Monat */
function writeSums_(M, cfg) {
  const st = monthStats_(M), yearStats = {};
  M.pcols.forEach(q => yearStats[q.name] = { h: 0, u: 0, fb: 0 });
  monthSheets_().filter(x => x.y === M.y).forEach(x => {
    const X = x.sh.getSheetId() === M.sh.getSheetId() ? M : load_(x.sh, cfg); if (!X) return;
    const s = monthStats_(X);
    Object.keys(yearStats).forEach(n => { if (!s[n]) return; yearStats[n].u += s[n].u; yearStats[n].fb += s[n].fb; if (x.m <= M.m) yearStats[n].h += s[n].h; });
  });
  const r0 = ROW_D1 + M.days + 1, vals = SUMS.map(l => { const row = new Array(M.lastCol).fill(''); row[M.cols.datum - 1] = l; return row; });
  M.pcols.forEach(q => {
    const s = st[q.name], y = yearStats[q.name], p = q.p, acc = (+p.ue || 0) + y.h, c = q.col - 1;
    const v = [s.bd, s.we, s.bdh, s.h, acc, fz_(acc), y.u, (p.ur === undefined ? 31 : p.ur) - y.u, y.fb, (p.fb === undefined ? 5 : p.fb) - y.fb];
    v.forEach((x, i) => vals[i][c] = x);
  });
  M.sh.getRange(r0, 1, SUMS.length, M.lastCol).setValues(vals);
}

function showList_(title, list) {
  const html = '<div style="font:14px Arial;line-height:1.5"><ul style="padding-left:18px">' + list.map(x => '<li>' + esc_(x) + '</li>').join('') + '</ul></div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(420), title);
}
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c])); }

/* ---------- Monat anlegen ---------- */
function menuNeuerMonat() {
  const ui = SpreadsheetApp.getUi(), ms = monthSheets_();
  const next = ms.length ? norm_(ms[ms.length - 1].y, ms[ms.length - 1].m + 1) : norm_(new Date().getFullYear(), new Date().getMonth() + 1);
  const res = ui.prompt('Neuen Monat anlegen', 'Monat als MM.JJJJ (Vorschlag: ' + pad_(next.m + 1) + '.' + next.y + ')', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const t = (res.getResponseText().trim() || (pad_(next.m + 1) + '.' + next.y)).match(/^(\d{1,2})\.(\d{4})$/);
  if (!t) { ui.alert('Bitte im Format MM.JJJJ eingeben, z. B. 03.2027.'); return; }
  const y = +t[2], m = +t[1] - 1;
  if (findMonth_(y, m)) { ui.alert('Das Blatt „' + MONATE[m] + ' ' + y + '“ gibt es schon.'); return; }
  createMonth_(y, m);
}
function orderTeam_(team) {
  const o = p => p.role === 'CA' ? 9 : p.nd ? 8 : { OA: 1, FA: 2, AA: 3 }[p.role] || 5;
  return team.map((p, i) => [p, i]).sort((a, b) => o(a[0]) - o(b[0]) || a[1] - b[1]).map(x => x[0]);
}
function createMonth_(y, m) {
  const ss = SpreadsheetApp.getActive(), cfg = cfg_(), days = dim_(y, m);
  const people = orderTeam_(cfg.team.filter(p => activeInMonth_(p, y, m)));
  const head = [H.TAG, H.DATUM, H.A1, H.A2, H.RUF, H.WUN, ...people.map(p => p.name), H.STAFF, H.SAELE, H.NOTE, ...NEF_COLS];
  const roles = ['', '', '', '', '', '', ...people.map(p => p.role + (p.nd ? ' (keine Dienste)' : '')), '', '', '', ...NEF_COLS.map(() => '')];
  const W = head.length;
  const sh = ss.insertSheet(MONATE[m] + ' ' + y, ss.getSheets().length);
  sh.getRange(ROW_TITLE, 1).setValue('Dienstplan Anästhesie – ' + MONATE[m] + ' ' + y).setFontSize(14).setFontWeight('bold');
  sh.getRange(ROW_INFO, 1).setValue('Fest: U, FB, 21 …   Wunsch: U? (gewünscht), U! (unbedingt), +D / -D (Dienst / kein Dienst).   Menü „Dienstplan“ oben für Prüfen, Vorschlagen, Auswertung.').setFontColor('#555555');
  if (cfg.marks.length) { const lr = sh.getRange(ROW_INFO, 7, 1, cfg.marks.length); lr.setValues([cfg.marks.map(x => x.l)]).setBackgrounds([cfg.marks.map(x => x.col)]).setFontSize(9).setWrap(true); }
  sh.getRange(ROW_HEAD, 1, 1, W).setValues([head]).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle').setBackground('#dfe4f5');
  sh.getRange(ROW_POS, 1, 1, W).setValues([roles]).setFontColor('#555555').setBackground('#eef1fa');
  const rows = [], notes = [];
  for (let d = 1; d <= days; d++) {
    const i = dayInfo_(y, m, d), row = new Array(W).fill('');
    row[0] = WT[i.w]; row[1] = new Date(y, m, d);
    row[head.indexOf(H.SAELE)] = i.wk ? cfg.set.saele : '';
    row[head.indexOf(H.NOTE)] = i.ft;
    rows.push(row); notes.push(new Array(W).fill(''));
  }
  sh.getRange(ROW_D1, 1, days, W).setValues(rows);
  sh.getRange(ROW_D1, 2, days, 1).setNumberFormat('dd.MM.');
  const M = makeModel_(y, m, head, roles, rows, notes, cfg); M.sh = sh; M.lastCol = W;
  // Auswahlmenüs
  const list = [];
  Object.keys(cfg.codes).forEach(k => { list.push(k); if (cfg.codes[k].cat === 'Wunsch') list.push(k + '!'); else if (cfg.codes[k].cat !== 'Dienst') { list.push(k + '?'); list.push(k + '!'); } });
  const dvCodes = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build();
  if (people.length) sh.getRange(ROW_D1, 7, days, people.length).setDataValidation(dvCodes);
  const names = n => SpreadsheetApp.newDataValidation().requireValueInList(n.length ? n : ['–'], true).setAllowInvalid(true).build();
  sh.getRange(ROW_D1, 3, days, 1).setDataValidation(names(people.filter(p => canSlot_(p, 'a1')).map(p => p.name)));
  sh.getRange(ROW_D1, 4, days, 1).setDataValidation(names(people.filter(p => canSlot_(p, 'a2')).map(p => p.name)));
  sh.getRange(ROW_D1, 5, days, 1).setDataValidation(names(people.filter(p => p.role === 'CA').map(p => p.name)));
  if (NEF_COLS.length) sh.getRange(ROW_D1, W - NEF_COLS.length + 1, days, NEF_COLS.length).setDataValidation(names(cfg.team.map(p => p.name)));
  // Layout
  sh.setFrozenRows(ROW_POS); sh.setFrozenColumns(2);
  sh.setColumnWidth(1, 34); sh.setColumnWidth(2, 54); sh.setColumnWidths(3, 3, 92); sh.setColumnWidth(6, 80);
  if (people.length) sh.setColumnWidths(7, people.length, 58);
  sh.setColumnWidth(head.indexOf(H.STAFF) + 1, 64); sh.setColumnWidth(head.indexOf(H.SAELE) + 1, 52); sh.setColumnWidth(head.indexOf(H.NOTE) + 1, 240);
  sh.getRange(ROW_D1, 1, days + 1 + SUMS.length, W).setHorizontalAlignment('center');
  sh.getRange(ROW_D1, head.indexOf(H.NOTE) + 1, days, 1).setHorizontalAlignment('left');
  sh.getRange(ROW_HEAD, 1, days + 2, W).setBorder(true, true, true, true, true, true, '#c9cfe0', SpreadsheetApp.BorderStyle.SOLID);
  const hol = holidays_(y);
  for (let d = 1; d <= days; d++) if (hol[m + '-' + d]) sh.getRange(ROW_D1 + d - 1, 1, 1, 2).setFontColor('#c0392b').setFontWeight('bold');
  writeAll_(M); writeSums_(M, cfg);
  sh.getRange(ROW_D1 + days + 1, 1, SUMS.length, W).setBackground('#f3f4f8').setFontWeight('bold');
  // Schutz nur als Warnung
  [sh.getRange(ROW_TITLE, 1, ROW_POS, W), sh.getRange(ROW_D1 + days + 1, 1, SUMS.length, W), sh.getRange(ROW_D1, 1, days, 2), sh.getRange(ROW_D1, 6, days, 1),
   sh.getRange(ROW_D1, head.indexOf(H.STAFF) + 1, days, 1)].forEach(r => r.protect().setDescription('Dienstplan – bitte nur nach Rücksprache ändern').setWarningOnly(true));
  ss.setActiveSheet(sh);
  ss.toast('„' + sh.getName() + '“ angelegt mit ' + people.length + ' Personen.', 'Dienstplan', 5);
}
function menuPersonenNachtragen() {
  const sh = activeMonth_(); if (!sh) return;
  const cfg = cfg_(), M = load_(sh, cfg), have = new Set(M.pcols.map(q => q.name));
  const add = orderTeam_(cfg.team.filter(p => !have.has(p.name) && activeInMonth_(p, M.y, M.m)));
  if (!add.length) { SpreadsheetApp.getUi().alert('Alle Personen aus „Team“, die in diesem Monat da sind, haben schon eine Spalte.'); return; }
  const at = M.cols.staff;
  sh.insertColumnsBefore(at, add.length);
  sh.getRange(ROW_HEAD, at, 1, add.length).setValues([add.map(p => p.name)]);
  sh.getRange(ROW_POS, at, 1, add.length).setValues([add.map(p => p.role)]);
  const src = sh.getRange(ROW_D1, 7, 1, 1).getDataValidation();
  if (src) sh.getRange(ROW_D1, at, M.days, add.length).setDataValidation(src);
  sh.setColumnWidths(at, add.length, 58);
  const N = load_(sh, cfg_()); writeAll_(N); writeSums_(N, cfg);
  SpreadsheetApp.getActive().toast(add.map(p => p.name).join(', ') + ' ergänzt.', 'Dienstplan', 5);
}

/* ---------- Ich bin … / eigene Spalte / Seitenleiste ---------- */
function me_() {
  const up = PropertiesService.getUserProperties(), saved = up.getProperty('me');
  if (saved) return saved;
  let mail = ''; try { mail = Session.getActiveUser().getEmail().toLowerCase(); } catch (e) {}
  if (mail) { const p = cfg_().team.find(x => x.mail && x.mail === mail); if (p) { up.setProperty('me', p.name); return p.name; } }
  return '';
}
function jumpToMe_(quiet) {
  const me = PropertiesService.getUserProperties().getProperty('me'); if (!me) return;
  const ss = SpreadsheetApp.getActive(), now = new Date();
  let sh = ss.getActiveSheet(); if (!ymOf_(sh)) sh = findMonth_(now.getFullYear(), now.getMonth()) || sh;
  const ym = ymOf_(sh); if (!ym) return;
  const head = sh.getRange(ROW_HEAD, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
  const c = head.indexOf(me) + 1; if (!c) return;
  const r = ym.y === now.getFullYear() && ym.m === now.getMonth() ? ROW_D1 + now.getDate() - 1 : ROW_D1;
  ss.setActiveSheet(sh);
  sh.setActiveRange(sh.getRange(ROW_D1, c, dim_(ym.y, ym.m), 1));
  sh.setCurrentCell(sh.getRange(r, c));
}
function menuIchBin() {
  const t = HtmlService.createTemplate(
    '<div style="font:14px Arial"><p>Wähle deinen Namen. Das merkt sich die Tabelle nur für dein Google-Konto.</p>' +
    '<select id="n" style="font-size:15px;padding:6px;width:100%"><? names.forEach(function(n){ ?><option <?= n===me?"selected":"" ?>><?= n ?></option><? }) ?></select>' +
    '<p><button onclick="google.script.run.withSuccessHandler(function(){google.script.host.close()}).setMe(document.getElementById(\'n\').value)" style="font-size:15px;padding:6px 14px">Speichern</button></p></div>');
  t.names = cfg_().team.map(p => p.name); t.me = me_();
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(360).setHeight(200), 'Ich bin …');
}
function setMe(name) { PropertiesService.getUserProperties().setProperty('me', name); jumpToMe_(); }
function menuZuMir() { if (!me_()) { menuIchBin(); return; } jumpToMe_(); }
function menuSeitenleiste() {
  if (!me_()) { menuIchBin(); return; }
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('Seitenleiste').setTitle('Meine Wünsche'));
}
/** Daten für die Seitenleiste */
function sidebarData(sheetName) {
  const me = me_(), cfg = cfg_(), ms = monthSheets_(), now = new Date();
  let x = sheetName ? ms.find(q => q.sh.getName() === sheetName) : null;
  if (!x) x = ms.find(q => q.y === now.getFullYear() && q.m === now.getMonth()) || ms[ms.length - 1];
  if (!x) return { me, months: [], error: 'Noch kein Monatsblatt angelegt.' };
  const M = load_(x.sh, cfg), pc = pcolOf_(M, me), st = monthStats_(M)[me] || {};
  const days = [];
  for (let r = 0; r < M.days; r++) {
    const i = dayInfo_(M.y, M.m, r + 1), a1 = String(mget_(M, r, M.cols.a1)).trim(), a2 = String(mget_(M, r, M.cols.a2)).trim(), ruf = String(mget_(M, r, M.cols.ruf)).trim();
    let duty = '', mit = '';
    if (a1 === me) { duty = H.A1; mit = [a2, ruf && 'Ruf: ' + ruf].filter(Boolean).join(' · '); }
    else if (a2 === me) { duty = H.A2; mit = [a1, ruf && 'Ruf: ' + ruf].filter(Boolean).join(' · '); }
    else if (ruf === me) { duty = H.RUF; mit = [a1, a2].filter(Boolean).join(' · '); }
    M.cols.nef.forEach(c => { if (String(mget_(M, r, c)).trim() === me) duty = (duty ? duty + ', ' : '') + 'NEF'; });
    days.push({ d: r + 1, wd: WT[i.w], we: i.we || !!i.ft, ft: i.ft, val: pc ? String(mget_(M, r, pc)) : '', duty, mit,
                note: String(mget_(M, r, M.cols.note) || ''), active: isActive_(cfg.byName[me], new Date(M.y, M.m, r + 1)) });
  }
  const codes = Object.keys(cfg.codes).map(k => ({ k, l: cfg.codes[k].l, cat: cfg.codes[k].cat }));
  return { me, sheet: x.sh.getName(), months: ms.map(q => q.sh.getName()), hasCol: !!pc, days, codes, stats: st };
}
function sidebarSet(sheetName, day, value) {
  const me = me_(), sh = SpreadsheetApp.getActive().getSheetByName(sheetName); if (!sh || !me) return false;
  const cfg = cfg_(), M = load_(sh, cfg), pc = pcolOf_(M, me); if (!pc) return false;
  const cell = sh.getRange(ROW_D1 + day - 1, pc), old = cell.getValue();
  cell.setValue(value);
  onEdit({ range: cell, value, oldValue: old, source: SpreadsheetApp.getActive() });   // gleiche Automatik wie beim Tippen
  return true;
}

/* ---------- Ersteinrichtung ---------- */
function menuSetup() {
  const ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  let ts = ss.getSheetByName('Team');
  if (!ts) {
    ts = ss.insertSheet('Team', 0);
    ts.getRange(1, 1, 1, TEAM_HEAD.length).setValues([TEAM_HEAD]).setFontWeight('bold').setWrap(true).setBackground('#dfe4f5');
    ts.getRange(2, 1, 4, TEAM_HEAD.length).setValues([
      ['Beispiel Chef', 'Che', 'CA', false, 100, 0, 0, 0, 0, 31, 5, 0, '', ''],
      ['Beispiel Oberarzt', 'OAB', 'OA', false, 100, 4, 2, 6, 2, 31, 5, 0, '', ''],
      ['Beispiel Fachärztin', 'FAB', 'FA', false, 100, 4, 2, 6, 2, 31, 5, 0, '', ''],
      ['Beispiel Rotantin', 'ROT', 'AA', false, 100, 4, 2, 6, 2, 31, 5, 0, '01.02.2027-30.04.2027', '']]);
    ts.getRange(2, 3, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['CA', 'OA', 'FA', 'AA'], true).build());
    ts.getRange(2, 4, 200, 1).insertCheckboxes();
    ts.setFrozenRows(1); ts.setColumnWidth(1, 180); ts.setColumnWidth(13, 300); ts.setColumnWidth(14, 200);
    ts.getRange(1, 1, 1, TEAM_HEAD.length).protect().setDescription('Spaltenköpfe').setWarningOnly(true);
  }
  let cs = ss.getSheetByName('Kürzel');
  if (!cs) {
    cs = ss.insertSheet('Kürzel', 1);
    cs.getRange(1, 1, 1, CODE_HEAD.length).setValues([CODE_HEAD]).setFontWeight('bold').setBackground('#dfe4f5');
    cs.getRange(2, 1, DEFAULT_CODES.length, CODE_HEAD.length).setValues(DEFAULT_CODES.map(r => r.slice(0, 6)));
    cs.getRange(2, 3, 100, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CATS, true).build());
    cs.getRange(2, 4, 100, 1).insertCheckboxes();
    cs.getRange(2, 4, DEFAULT_CODES.length, 1).setValues(DEFAULT_CODES.map(r => [r[3]]));
    DEFAULT_CODES.forEach((r, i) => cs.getRange(2 + i, 1).setBackground(r[6]));
    cs.setFrozenRows(1); cs.setColumnWidth(1, 150); cs.setColumnWidth(2, 260);
    cs.getRange(1, 1, cs.getMaxRows(), CODE_HEAD.length).protect().setDescription('Kürzel – nur nach Absprache ändern').setWarningOnly(true);
  }
  let fsh = ss.getSheetByName('Farben');
  if (!fsh) {
    fsh = ss.insertSheet('Farben', 2);
    fsh.getRange(1, 1, 1, 2).setValues([['Markierung (Zelle einfärben = Farbe)', 'Erklärung']]).setFontWeight('bold').setBackground('#dfe4f5');
    fsh.getRange(2, 1, DEFAULT_MARKS.length, 1).setValues(DEFAULT_MARKS.map(x => [x[0]])).setBackgrounds(DEFAULT_MARKS.map(x => [x[1]]));
    fsh.getRange(2, 2).setValue('Diese Farben könnt ihr im Plan von Hand auf Zellen setzen (Füllfarbe). Das Skript überschreibt sie nicht. Farben hier ändern = Legende ändern.');
    fsh.setColumnWidth(1, 260); fsh.setColumnWidth(2, 520); fsh.setFrozenRows(1);
  }
  let es = ss.getSheetByName('Einstellungen');
  if (!es) {
    es = ss.insertSheet('Einstellungen', 2);
    es.getRange(1, 1, 5, 2).setValues([['Einstellung', 'Wert'], ['OP-Säle pro Werktag (Standard)', 4], ['Leute draußen zusätzlich', 3],
      ['Dienst-Kürzel Mo–Fr', '21'], ['Dienst-Kürzel WE/Feiertag', '24']]);
    es.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#dfe4f5'); es.setColumnWidth(1, 260);
    es.getRange(7, 1, 4, 1).setValues([['Benötigt pro Werktag = Säle × 1 + Leute draußen (Chef zählt nicht; fehlt der Chef, +1).'],
      ['Rufdienst nötig, wenn kein Oberarzt im Dienst ist.'], ['OA → Dienst 1 (oder 2) · FA → Dienst 1 oder 2 · AA → nur Dienst 2 · CA → Rufdienst.'],
      ['Überstunden: Dienst = Dauer − 16 Std.; d und A = −8 Std. (nur an Werktagen). FZ-Tage = Stunden ÷ 8, gerundet.']]).setFontColor('#555555');
    es.getRange(1, 1, 5, 2).protect().setDescription('Einstellungen').setWarningOnly(true);
  }
  ss.setActiveSheet(ts);
  ui.alert('Fertig eingerichtet.\n\n1. Im Blatt „Team“ die Beispiel-Zeilen durch euer Team ersetzen.\n2. Menü „Dienstplan“ → „Neuen Monat anlegen“.\n3. Jede:r einmal „Ich bin …“ wählen.');
}
