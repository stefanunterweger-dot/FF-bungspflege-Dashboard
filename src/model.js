'use strict';
/* =====================================================================
   Datenmodell + Rechenlogik – bildet die Formeln der Excel-Datei nach
   (Hilfe, Rang-Spalten, Anwesenheitsreiter, Jahresauswertung,
   Kameraden-Statistik, Zu wenig Übungen, Kreuzerl-Schutz).
   ===================================================================== */

const M_FIRST = 5, M_LAST = 154;          // Mitglieder
const U_FIRST = 5, U_LAST = 304;          // Übungen
const G_FIRST = 6, G_LAST = 205;          // Gutpunkte
const A_FIRST = 7, A_LAST = 156, A_COL = 9, A_COUNT = 40; // Anwesenheitsreiter (I7:AV156)
const SPEICHER = 'Kreuzerl-Speicher';

// Indizes in Listen!C2:C12
const T = { AS: 0, MA: 1, EG: 2, CH: 3, Z1: 4, Z2: 5, GES: 6, WIN: 7, ASS: 8, EGS: 9, SONST: 10 };

const SHEETS = [
  { name: '1. Zug', key: 'Z1', kurz: 'Zug 1', zug: 0, types: [T.Z1, T.Z2, T.GES, T.WIN], sonder: [], pflicht: [T.Z1, T.GES, T.WIN], other: [T.Z2] },
  { name: '2. Zug', key: 'Z2', kurz: 'Zug 2', zug: 1, types: [T.Z1, T.Z2, T.GES, T.WIN], sonder: [], pflicht: [T.Z2, T.GES, T.WIN], other: [T.Z1] },
  { name: 'Atemschutzträger', key: 'AS', kurz: 'ATS', flag: 'ats', types: [T.AS], sonder: [T.ASS], pflicht: [T.AS], other: [] },
  { name: 'Maschinisten', key: 'MA', kurz: 'MA', flag: 'ma', types: [T.MA], sonder: [], pflicht: [T.MA], other: [] },
  { name: 'Einsatzgruppe', key: 'EG', kurz: 'EG', flag: 'eg', types: [T.EG], sonder: [T.EGS], pflicht: [T.EG], other: [] },
  { name: 'Chargen', key: 'CH', kurz: 'CH', flag: 'ch', types: [T.CH], sonder: [], pflicht: [T.CH], other: [] },
];
const SHEET_BY_KEY = Object.fromEntries(SHEETS.map((s) => [s.key, s]));

/* ---------- kleine Helfer ---------- */
const lc = (s) => String(s ?? '').toLocaleLowerCase('de');
const eq = (a, b) => lc(a) === lc(b);                // Excel-Vergleich "=" ist nicht case-sensitiv
const isNum = (v) => typeof v === 'number' && isFinite(v);
const N = (v) => (isNum(v) ? v : 0);
const str = (v) => (v === null || v === undefined ? '' : typeof v === 'number' ? String(v) : String(v));
const collator = new Intl.Collator('de', { sensitivity: 'accent' });
const xlCmp = (a, b) => collator.compare(String(a), String(b));
const xround = (x, d = 0) => { const f = Math.pow(10, d); const v = Math.abs(x) * f; return Math.sign(x) * Math.round(v + 1e-9) / f; };
const pct = (x) => (isNum(x) ? xround(x * 100) + '%' : '–');

const EPOCH = Date.UTC(1899, 11, 30);
const serialToDate = (s) => new Date(EPOCH + Math.round(s) * 86400000);
const dateToSerial = (d) => Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH) / 86400000);
const isoToSerial = (iso) => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); return m ? Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / 86400000) : ''; };
const serialToIso = (s) => { if (!isNum(s)) return ''; const d = serialToDate(s); return d.toISOString().slice(0, 10); };
const pad = (n) => String(n).padStart(2, '0');
const fmtDate = (s) => { if (!isNum(s)) return str(s); const d = serialToDate(s); return `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`; };
const fmtShort = (s) => { if (!isNum(s)) return ''; const d = serialToDate(s); return `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.`; };
const WT = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
const weekday = (s) => (isNum(s) ? WT[serialToDate(s).getUTCDay()] : '');
const fmtTime = (v) => {
  if (isNum(v)) { let m = Math.round((v % 1) * 1440); return `${Math.floor(m / 60)}:${pad(m % 60)}`; }
  return str(v);
};
const parseTime = (s) => {
  s = String(s ?? '').trim();
  const m = /^(\d{1,2})[:.](\d{2})$/.exec(s);
  if (m && +m[1] < 24 && +m[2] < 60) return (+m[1] * 60 + +m[2]) / 1440;
  return s;
};
const todaySerial = () => dateToSerial(new Date());

/* ---------- Datei → Modell ---------- */
function parseAufbau(s) {
  const h = s.indexOf('#');
  if (!s.startsWith('A:') || h < 0) return null;
  return { rows: s.slice(2, h).split(';').slice(0, A_LAST - A_FIRST + 1), cols: s.slice(h + 1).split(';').slice(0, A_COUNT).map((x) => Math.trunc(Number(x) || 0)) };
}
/* Kreuzerl, die nirgends zählen: in Spalten ohne Termin oder in Zeilen ohne Namen */
async function scanOrphans(wb, calc) {
  let n = 0;
  for (const def of SHEETS) {
    const L = calc.sheets[def.key], doc = await wb.sheet(def.name);
    for (let j = 0; j < A_COUNT; j++) {
      for (let i = 0; i <= A_LAST - A_FIRST; i++) {
        if (j < L.cols.length && i < L.rows.length) continue;
        if (str(doc.get(numToCol(A_COL + j) + (A_FIRST + i))).trim()) n++;
      }
    }
  }
  return n;
}
async function readModel(wb) {
  const st = {
    members: [], uebungen: [], gutpunkte: [], kreuzerl: {}, warnings: [],
    settings: {}, listen: {}, kommando: { beauftragte: [], unterschriften: [], fahrzeuge: [] },
  };
  for (const n of ['Mitglieder', 'Übungen', 'Gutpunkte', 'Einstellungen', 'Listen', 'Kommando', ...SHEETS.map((s) => s.name)]) {
    if (!wb.has(n)) throw new Error('Diese Datei passt nicht: Reiter „' + n + '“ fehlt.');
  }
  // Listen
  const li = await wb.sheet('Listen');
  st.listen.funktionen = [];
  for (let r = 2; r <= 21; r++) { const v = str(li.get('A' + r)).trim(); if (v) st.listen.funktionen.push(v); }
  st.listen.zuege = [str(li.get('B2')), str(li.get('B3'))];
  st.listen.arten = []; st.listen.bez = []; st.listen.reihe = [];
  for (let r = 2; r <= 12; r++) {
    st.listen.arten.push(str(li.get('C' + r)));
    st.listen.bez.push(str(li.get('D' + r)));
    st.listen.reihe.push(li.get('E' + r));
  }
  st.listen.arten[T.Z1] = st.listen.zuege[0];
  st.listen.arten[T.Z2] = st.listen.zuege[1];

  // Einstellungen
  const es = await wb.sheet('Einstellungen');
  st.settings = { stunden: es.get('C5'), mindest: es.get('C6'), jahr: es.get('C7'), hinweis: str(es.get('B11')) };

  // Kommando
  const ko = await wb.sheet('Kommando');
  for (let r = 5; r <= 20; r++) st.kommando.beauftragte.push({ r, f: str(ko.get('A' + r)), dg: str(ko.get('B' + r)), nach: str(ko.get('C' + r)), vor: str(ko.get('D' + r)) });
  for (let r = 24; r <= 27; r++) st.kommando.unterschriften.push({ r, f: str(ko.get('A' + r)), dg: str(ko.get('B' + r)), nach: str(ko.get('C' + r)), vor: str(ko.get('D' + r)) });
  for (let r = 31; r <= 38; r++) st.kommando.fahrzeuge.push({ r, name: str(ko.get('A' + r)) });

  // Mitglieder
  const ms = await wb.sheet('Mitglieder');
  const rowKey = {}, curKeys = new Set();   // Excel-Zeile → "Nachname|Vorname" (nur Zeilen mit Nachnamen)
  for (let r = M_FIRST; r <= M_LAST; r++) {
    const m = {
      nach: str(ms.get('B' + r)), vor: str(ms.get('C' + r)), zug: str(ms.get('D' + r)), gruppe: ms.get('E' + r),
      ats: str(ms.get('F' + r)), ma: str(ms.get('G' + r)), eg: str(ms.get('H' + r)), ch: str(ms.get('I' + r)),
      funktion: str(ms.get('J' + r)), reserve: str(ms.get('K' + r)), bem: str(ms.get('L' + r)),
    };
    if (typeof m.gruppe === 'string' && /^\d+$/.test(m.gruppe.trim())) m.gruppe = +m.gruppe.trim();
    if ([m.nach, m.vor, m.zug, str(m.gruppe), m.funktion, m.bem].some((x) => x !== '')) st.members.push(m);
    if (m.nach.trim() !== '') { const k = m.nach + '|' + m.vor; rowKey[r] = k; curKeys.add(k); }
  }
  // Übungen
  const us = await wb.sheet('Übungen');
  for (let r = U_FIRST; r <= U_LAST; r++) {
    const u = { datum: us.get('B' + r), art: str(us.get('C' + r)), thema: str(us.get('D' + r)), zeit: us.get('E' + r), gest: str(us.get('F' + r)), ort: str(us.get('G' + r)), bem: str(us.get('H' + r)) };
    if (u.datum !== '' || u.art || u.thema || u.zeit !== '' || u.gest || u.ort || u.bem) st.uebungen.push(u);
  }
  // Gutpunkte
  const gs = await wb.sheet('Gutpunkte');
  for (let r = G_FIRST; r <= G_LAST; r++) {
    const g = { datum: gs.get('B' + r), kamerad: str(gs.get('C' + r)), bem: str(gs.get('G' + r)) };
    if (g.datum !== '' || g.kamerad || g.bem) st.gutpunkte.push(g);
  }

  // Kreuzerl: Anwesenheitsreiter + Kreuzerl-Speicher (wie das Makro "KreuzerlPruefen")
  const calc = compute(st);
  let sp = null, spRows = [], spAufbau = {};
  if (wb.has(SPEICHER)) {
    sp = await wb.sheet(SPEICHER);
    for (let r = 2; r < 20000; r++) {
      const a = str(sp.get('A' + r));
      if (!a) break;
      spRows.push({ blatt: a, nach: str(sp.get('B' + r)), vor: str(sp.get('C' + r)), d: Math.trunc(Number(sp.get('D' + r)) || 0), w: lc(str(sp.get('E' + r)).trim()) });
    }
    for (let r = 2; r <= 7; r++) { const b = str(sp.get('G' + r)); if (b) spAufbau[b] = str(sp.get('H' + r)); }
    // Umbenennung ohne Makros erkennen (wie KreuzerlWiederherstellen): Name stand beim letzten Abgleich in Zeile R,
    // ist jetzt verschwunden, und in Zeile R steht ein neuer, vorher unbekannter Name.
    const prev = new Map();
    for (let r = 2; r <= M_LAST - M_FIRST + 2; r++) { const k = str(sp.get('J' + r)); if (k) prev.set(k, Math.trunc(Number(sp.get('K' + r)) || 0)); }
    for (const [oldK, row] of prev) {
      if (curKeys.has(oldK)) continue;
      const newK = rowKey[row];
      if (!newK || prev.has(newK)) continue;
      const [on, ov] = oldK.split('|'), [nn, nv] = newK.split('|');
      for (const e of spRows) if (e.nach === on && e.vor === ov) { e.nach = nn; e.vor = nv; }
      for (const g of st.gutpunkte) if (g.kamerad === on + ' ' + ov) g.kamerad = nn + ' ' + nv;
      st.warnings.push(`Umbenennung erkannt: „${on} ${ov}“ → „${nn} ${nv}“ – Kreuzerl und Gutpunkte wurden übernommen.`);
    }
  }
  st.layoutChanged = [];
  for (const def of SHEETS) {
    const L = calc.sheets[def.key];
    const doc = await wb.sheet(def.name);
    const shown = new Set(L.rows.map((m) => m.nach + '|' + m.vor));
    const cell = (i, j) => str(doc.get(numToCol(A_COL + j) + (A_FIRST + i)));
    const stored = spAufbau[def.name];
    const useSpeicher = spRows.length > 0 && stored && stored !== L.aufbau;
    if (useSpeicher) {
      // Aufbau wurde ohne Makros geändert: Kreuzerl nach Name + Datum aus dem Speicher …
      for (const e of spRows) if (e.blatt === def.name && e.d > 0 && e.w) st.kreuzerl[`${def.name}|${e.nach}|${e.vor}|${e.d}`] = e.w;
      // … aber Zellen, deren Bedeutung sich nicht geändert hat (gleicher Name in der Zeile, gleiches oder neues Datum
      // in der Spalte), gelten wie im Raster – so bleiben z. B. am iPhone in Excel gesetzte Kreuzerl erhalten.
      const old = parseAufbau(stored);
      if (old) L.rows.forEach((m, i) => {
        if (old.rows[i] !== `${m.nach},${m.vor}`) return;
        L.cols.forEach((col, j) => {
          const oc = old.cols[j] || 0, nc = Math.trunc(col.date);
          if (oc !== nc && oc !== 0) return;
          const raw = cell(i, j), k = `${def.name}|${m.nach}|${m.vor}|${col.date}`;
          if (raw.trim()) st.kreuzerl[k] = lc(raw); else if (oc === nc) delete st.kreuzerl[k];
        });
      });
      st.layoutChanged.push(def.name);
      st.warnings.push(`„${def.name}“: Mitglieder oder Übungen wurden ohne Makros geändert (z. B. in Excel am iPhone). Die Kreuzerl wurden nach Name und Datum zugeordnet – bitte diesen Reiter kontrollieren.`);
    } else {
      L.rows.forEach((m, i) => {
        L.cols.forEach((col, j) => {
          const raw = cell(i, j);   // nicht trimmen: " x" zählt in Excel nicht – der Datencheck meldet es
          if (raw.trim()) st.kreuzerl[`${def.name}|${m.nach}|${m.vor}|${col.date}`] = lc(raw);
        });
      });
      for (const e of spRows) {
        if (e.blatt === def.name && !shown.has(e.nach + '|' + e.vor) && e.d > 0 && e.w) st.kreuzerl[`${def.name}|${e.nach}|${e.vor}|${e.d}`] = e.w;
      }
    }
  }
  st.orphanMarks = await scanOrphans(wb, calc);
  return st;
}

/* ---------- Rechenkern ---------- */
function compute(st, today = todaySerial()) {
  const A = st.listen.arten;
  const zuege = st.listen.zuege;
  const isArt = (u, t) => A[t] !== '' && eq(u.art, A[t]);
  const artIdx = (art) => { for (let i = 0; i < A.length; i++) if (A[i] !== '' && eq(art, A[i])) return i; return -1; };

  const members = st.members.map((m, i) => ({
    ...m, row: i, key: m.nach + '|' + m.vor, x: m.nach + ' ' + m.vor, valid: m.nach !== '',
    res: eq(m.reserve, 'Ja'),
    zugIdx: m.nach !== '' ? (zuege[0] !== '' && eq(m.zug, zuege[0]) ? 0 : zuege[1] !== '' && eq(m.zug, zuege[1]) ? 1 : -1) : -1,
  }));
  const valid = members.filter((m) => m.valid);
  const resByName = new Set(valid.filter((m) => m.res).map((m) => lc(m.nach) + '|' + lc(m.vor)));
  const isRes = (m) => resByName.has(lc(m.nach) + '|' + lc(m.vor));

  // Zugskommandant laut Kommando (Zeilen 24/25) oder Funktion
  const zkK = st.kommando.unterschriften.slice(0, 2);
  const isZK = (m) => m.funktion === 'Zugskommandant' || zkK.some((k) => k.nach !== '' && eq(m.nach, k.nach) && eq(m.vor, k.vor));

  const ex = st.uebungen.map((u, i) => ({ ...u, row: i, t: artIdx(u.art) })).filter((u) => isNum(u.datum));

  // Gutpunkte
  const gpRanks = ex.filter((u) => [T.AS, T.MA, T.EG, T.ASS, T.EGS].includes(u.t));
  const findMember = (x) => valid.find((m) => eq(m.x, x));
  const gps = st.gutpunkte.map((g, i) => {
    const o = { ...g, row: i, art: '', zaehlt: '', zug: '', member: null };
    if (g.kamerad === '') { /* leer */ } else { const m = findMember(g.kamerad); o.member = m || null; o.zug = m ? m.zug : '?'; }
    if (g.datum !== '') { const u = gpRanks.find((u) => u.datum === g.datum); o.art = u ? u.art : 'keine passende Übung'; o.uebung = u || null; }
    if (g.datum !== '' && g.kamerad !== '') {
      let flag = '?';
      if (o.member && o.uebung) {
        const t = o.uebung.t;
        flag = t === T.AS || t === T.ASS ? o.member.ats : t === T.MA ? o.member.ma : t === T.EG || t === T.EGS ? o.member.eg : '?';
      }
      o.zaehlt = !o.member ? '?' : eq(flag, 'Ja') ? 'nein' : flag === '?' ? '?' : 'ja';
    }
    return o;
  });

  const sheets = {};
  for (const def of SHEETS) {
    let rows;
    if (def.zug !== undefined) rows = valid.filter((m) => m.zugIdx === def.zug);
    else rows = valid.filter((m) => eq(m[def.flag], 'Ja')).sort((a, b) => xlCmp(a.x, b.x) || a.row - b.row);
    rows = rows.slice(0, A_LAST - A_FIRST + 1);
    const base = ex.filter((u) => def.types.includes(u.t)).sort((a, b) => a.datum - b.datum || a.row - b.row);
    const son = ex.filter((u) => def.sonder.includes(u.t)).sort((a, b) => a.datum - b.datum || a.row - b.row);
    const all = base.concat(son);
    const cols = all.slice(0, A_COUNT).map((u) => ({
      u, date: u.datum, t: u.t, art: u.art, thema: u.thema,
      pflicht: def.pflicht.includes(u.t), sonder: def.sonder.includes(u.t), other: def.other.includes(u.t),
    }));
    const mk = (m, c) => st.kreuzerl[`${def.name}|${m.nach}|${m.vor}|${c.date}`] || '';
    for (const c of cols) {
      c.marks = rows.map((m) => mk(m, c));
      c.held = c.date > today || c.marks.some((v) => v !== '');
      c.past = c.date <= today;
      c.teilnehmer = c.marks.filter((v) => v === 'x' || v === 'g').length;
    }
    const sollYear = cols.filter((c) => c.held && c.pflicht).length;
    const sollToday = cols.filter((c) => c.held && c.pflicht && c.past).length;
    const stats = rows.map((m, i) => {
      const res = isRes(m);
      const E = res ? '–' : sollYear;
      let F = 0, eP = 0, eAll = 0;
      for (const c of cols) {
        if (!c.held || !c.past) continue;
        const v = c.marks[i];
        if (v === 'x' || v === 'g') F++;
        if (v === 'e') { eAll++; if (c.pflicht) eP++; }
      }
      let gpCount = 0;
      if (def.zug !== undefined) gpCount = gps.filter((g) => eq(g.kamerad, m.x) && g.zaehlt === 'ja' && isNum(g.datum) && g.datum <= today).length;
      F += gpCount;
      const G = isNum(E) ? Math.min(eP, Math.max(0, sollToday - F)) : eAll;
      const H = !isNum(E) ? '' : sollToday === 0 ? '' : Math.min(1, F / sollToday);
      return { m, res, E, F, G, H, gp: gpCount };
    });
    const pflichtige = stats.filter((s) => isNum(s.E)).length;
    const hs = stats.map((s) => s.H).filter(isNum);
    const avgH = hs.length ? hs.reduce((a, b) => a + b, 0) / hs.length : null;
    const sumF = stats.reduce((a, s) => a + s.F, 0);
    const ja = {
      pflichtige, C: sollYear, D: sollToday, E: sumF,
      F: pflichtige === 0 || sollToday === 0 || avgH === null ? '–' : avgH,
    };
    ja.G = pflichtige === 0 || sollYear === 0 ? '–' : isNum(ja.F) ? ja.F * sollToday / sollYear : 0;
    ja.H = sumF * N(st.settings.stunden);
    // Aufbau-Text wie im Makro (zum Erkennen von Änderungen ohne Makros)
    let aufbau = 'A:';
    for (let i = 0; i < A_LAST - A_FIRST + 1; i++) aufbau += i < rows.length ? `${rows[i].nach},${rows[i].vor};` : ',;';
    aufbau += '#';
    for (let j = 0; j < A_COUNT; j++) aufbau += (j < cols.length ? Math.trunc(cols[j].date) : 0) + ';';
    sheets[def.key] = { def, rows, cols, overflow: all.length - cols.length, sollYear, sollToday, stats, ja, aufbau };
  }

  // Jahresauswertung (Reihenfolge wie im Reiter)
  const jaOrder = ['Z1', 'Z2', 'AS', 'EG', 'MA', 'CH'];
  const jaRows = jaOrder.map((k) => ({ key: k, label: k === 'Z1' ? zuege[0] : k === 'Z2' ? zuege[1] : k === 'AS' ? 'Atemschutz' : SHEET_BY_KEY[k].name, ...sheets[k].ja }));
  const avg = (arr) => { const n = arr.filter(isNum); return n.length ? n.reduce((a, b) => a + b, 0) / n.length : '–'; };
  const jaTotal = {
    C: jaRows.reduce((a, r) => a + r.C, 0), D: jaRows.reduce((a, r) => a + r.D, 0), E: jaRows.reduce((a, r) => a + r.E, 0),
    F: avg(jaRows.map((r) => r.F)), G: avg(jaRows.map((r) => r.G)), H: jaRows.reduce((a, r) => a + r.H, 0),
  };
  const D = { Z1: sheets.Z1.ja.D, Z2: sheets.Z2.ja.D, AS: sheets.AS.ja.D, MA: sheets.MA.ja.D, EG: sheets.EG.ja.D, CH: sheets.CH.ja.D };

  // Kameraden-Statistik
  const statOf = (key, m) => { const s = sheets[key]; const i = s.rows.indexOf(m); return i >= 0 ? s.stats[i] : null; };
  const mindest = N(st.settings.mindest);
  let qn = 0;
  const kam = valid.map((m) => {
    const res = m.res;
    const z = m.zugIdx === 0 ? statOf('Z1', m) : m.zugIdx === 1 ? statOf('Z2', m) : null;
    const zD = m.zugIdx === 0 ? D.Z1 : m.zugIdx === 1 ? D.Z2 : 0;
    const area = { AS: statOf('AS', m), MA: statOf('MA', m), EG: statOf('EG', m), CH: statOf('CH', m) };
    const F = res || !z ? '' : z.E;
    const G = z ? z.F : '';
    const H = res ? 'Reserve' : z ? z.H : '';
    const I = z ? z.G : '';
    const Nsum = N(G) + N(area.AS?.F) + N(area.MA?.F) + N(area.EG?.F) + N(area.CH?.F);
    const O = Nsum * N(st.settings.stunden);
    const AK = ['AS', 'MA', 'EG', 'CH'];
    const R = res ? '' : (m.zugIdx === 0 ? D.Z1 : m.zugIdx === 1 ? D.Z2 : 0) + AK.reduce((a, k) => a + (area[k] ? D[k] : 0), 0);
    const fh = isNum(F) && isNum(H);
    let W = 0;
    if (!res) {
      const a1 = (isNum(F) && isNum(G) ? Math.max(0, G - F) : 0) + AK.reduce((a, k) => a + (area[k] && D[k] !== 0 ? Math.max(0, N(area[k].F) - D[k]) : 0), 0);
      const b1 = (fh ? F * (1 - H) : 0) + AK.reduce((a, k) => a + (area[k] && D[k] !== 0 ? (1 - N(area[k].H)) * D[k] : 0), 0);
      W = xround(Math.min(a1, b1));
    }
    const AC = W === 0 ? 0 : Math.max(0, xround(Math.min(fh ? F * (1 - H) : 0, W)));
    const tr = {}; let used = AC;
    for (const k of AK) {
      if (W === 0) { tr[k] = 0; continue; }
      const need = area[k] && D[k] !== 0 ? (1 - N(area[k].H)) * D[k] : 0;
      tr[k] = Math.max(0, xround(Math.min(need, W - used)));
      used += tr[k];
    }
    const V = res ? '' : xround((isNum(H) ? H * zD : 0) + AK.reduce((a, k) => a + (area[k] ? N(area[k].H) * D[k] : 0), 0) + N(W));
    const Tv = res || N(R) === 0 ? '' : Math.min(1, N(V) / R);
    let S;
    if (res) S = N(I) + AK.reduce((a, k) => a + (area[k] ? N(area[k].G) : 0), 0);
    else {
      S = (fh ? Math.min(N(I), Math.max(0, xround(F - H * F - AC, 6))) : N(I));
      for (const k of AK) {
        if (!area[k]) continue;
        S += D[k] === 0 ? N(area[k].G) : Math.min(N(area[k].G), Math.max(0, xround(D[k] - N(area[k].H) * D[k] - tr[k], 6)));
      }
    }
    let AB = 0; const teile = [];
    if (!res) {
      if (fh) {
        const p = xround((H * F + AC) / F, 6);
        if (p < mindest) AB++;
        teile.push({ k: 'Zug', p: (H * F + AC) / F, gp: AC, low: p < mindest });
      }
      const lab = { AS: 'ATS', MA: 'MA', EG: 'EG', CH: 'CH' };
      for (const k of AK) {
        if (!area[k] || D[k] === 0) continue;
        const pr = (N(area[k].H) * D[k] + tr[k]) / D[k];
        const low = xround(pr, 6) < mindest;
        if (low) AB++;
        teile.push({ k: lab[k], p: pr, gp: tr[k], low });
      }
    }
    let Q = '';
    if (!res && isNum(Tv) && (Tv < mindest || AB > 0)) Q = ++qn;
    const U = teile.map((t) => `${t.k} ${pct(t.p)}${t.gp > 0 ? ` (+${t.gp} Gutp.)` : ''}${t.low ? ' ▼' : ''}`).join(' · ');
    return { m, res, F, G, H, I, J: area.AS ? area.AS.F : '', K: area.MA ? area.MA.F : '', L: area.EG ? area.EG.F : '', M: area.CH ? area.CH.F : '', N: Nsum, O, Q, R, S, T: Tv, U, V, W, AB, teile, color: Q === '' ? 0 : Tv < mindest ? 2 : AB > 0 ? 1 : 0 };
  });
  const zuWenig = kam.filter((k) => k.Q !== '');

  // Hilfe: Gruppen-Ordnung (T/U/V) und Kürzel (W)
  const kuerzel = (m) => [m.funktion === 'Gruppenkommandant' ? 'GK' : '', m.funktion === 'Gruppenkommandant-Stv.' ? 'GK-Stv.' : '', eq(m.ats, 'Ja') ? 'ATS' : '', eq(m.eg, 'Ja') ? 'EG' : '', eq(m.ma, 'Ja') ? 'MA' : '', eq(m.reserve, 'Ja') ? 'Reserve' : ''].filter(Boolean).join(',');
  const fRank = (m) => (m.funktion === 'Gruppenkommandant' ? 1 : m.funktion === 'Gruppenkommandant-Stv.' ? 2 : 3);
  const zuege2 = [0, 1].map((zi) => {
    const zm = valid.filter((m) => m.zugIdx === zi);
    const zk = zm.filter(isZK);
    const grp = (g) => zm.filter((m) => !isZK(m) && str(m.gruppe) !== '' && eq(str(m.gruppe), str(g))).sort((a, b) => fRank(a) - fRank(b) || xlCmp(a.x, b.x) || a.row - b.row);
    const gruppen = [1, 2, 3].map((g) => ({ g, members: grp(g) }));
    const ohne = zm.filter((m) => !isZK(m) && str(m.gruppe) === '');
    return { zi, name: zuege[zi], zk, gruppen, ohne, all: zm };
  });

  // Jahr
  const dates = ex.map((u) => u.datum);
  const jahr = isNum(st.settings.jahr) ? st.settings.jahr : dates.length ? serialToDate(Math.min(...dates)).getUTCFullYear() : new Date().getFullYear();

  // Datencheck
  const check = [];
  const seen = {}; let dup = 0;
  for (const m of valid) { const k = lc(m.nach) + '|' + lc(m.vor); seen[k] = (seen[k] || 0) + 1; }
  for (const m of valid) if (seen[lc(m.nach) + '|' + lc(m.vor)] > 1) dup++;
  check.push({ label: 'Doppelte Namen in „Mitglieder“', n: dup, ok: dup === 0, msg: dup ? 'Namen müssen eindeutig sein (Kreuzerl und Gutpunkte hängen am Namen).' : 'keine doppelten Namen' });
  const ohneGr = valid.filter((m) => m.zug !== '' && str(m.gruppe) === '' && m.funktion !== 'Zugskommandant').length;
  check.push({ label: 'Kameraden mit Zug, aber ohne Gruppe', n: ohneGr, ok: ohneGr === 0, msg: ohneGr ? 'fehlen in Gruppeneinteilung und Einsatzbericht' : 'alle eingeteilt' });
  const maxGr = Math.max(0, ...zuege2.flatMap((z) => z.gruppen.map((g) => g.members.length)));
  check.push({ label: 'Größte Gruppe (Kameraden)', n: maxGr, ok: maxGr <= 15, msg: maxGr > 15 ? 'mehr als 15 passen nicht auf Gruppeneinteilung / Einsatzbericht' : 'passt (max. 15)' });
  const unvoll = st.uebungen.filter((u) => (u.datum === '' || !isNum(u.datum)) !== (u.art === '') || (u.datum !== '' && !isNum(u.datum))).length;
  check.push({ label: 'Übungen ohne Datum oder ohne Übungsart', n: unvoll, ok: unvoll === 0, msg: unvoll ? 'solche Zeilen erscheinen nirgends – Datum und Übungsart ergänzen' : 'alle vollständig' });
  const gpq = gps.filter((g) => g.zaehlt === '?').length;
  check.push({ label: 'Gutpunkte, die nicht zugeordnet werden können', n: gpq, ok: gpq === 0, msg: gpq ? 'Datum passt zu keiner Atemschutz-/Maschinisten-/Einsatzgruppenübung oder Name unbekannt' : 'alle zugeordnet' });
  const over = SHEETS.filter((d) => sheets[d.key].overflow > 0);
  check.push({ label: 'Mehr als 40 Termine in einem Reiter', n: over.length, ok: over.length === 0, msg: over.length ? 'zu viele Termine in: ' + over.map((d) => d.name).join(', ') : 'passt' });
  const bad = [];
  for (const def of SHEETS) {
    const L = sheets[def.key];
    L.cols.forEach((c) => c.marks.forEach((v, i) => { if (v && !['x', 'e', 'g'].includes(v)) bad.push({ blatt: def.name, name: L.rows[i].nach + ' ' + L.rows[i].vor, datum: c.date, wert: v }); }));
  }
  check.push({ label: 'Ungültige Einträge in den Anwesenheitsreitern', n: bad.length, ok: bad.length === 0, list: bad,
    msg: bad.length ? bad.slice(0, 4).map((b) => `${b.blatt} · ${b.name} · ${fmtShort(b.datum)}: „${b.wert.replace(/ /g, '␣')}“`).join(' · ') + (bad.length > 4 ? ` · … (${bad.length})` : '') + ' – zählen nicht; erlaubt sind nur x, e, g (ohne Leerzeichen)' : 'nur x / e / g' });
  const orph = st.orphanMarks || 0;
  check.push({ label: 'Kreuzerl ohne Übungstermin oder ohne Namen', n: orph, ok: orph === 0, msg: orph ? `${orph} Einträge zählen nicht – bitte in Excel prüfen bzw. löschen (neue Übungen am PC in der App anlegen)` : 'keine' });
  const lim = st.members.length > 150 || st.uebungen.length > 300 || st.gutpunkte.length > 200;
  check.push({ label: 'Platz in der Datei', n: lim ? 1 : 0, ok: !lim, msg: lim ? 'max. 150 Mitglieder, 300 Übungen, 200 Gutpunkte' : `${st.members.length}/150 Mitglieder · ${st.uebungen.length}/300 Übungen · ${st.gutpunkte.length}/200 Gutpunkte` });

  return { today, members, valid, ex, gps, sheets, jaRows, jaTotal, D, kam, zuWenig, zuege: zuege2, kuerzel, isZK, jahr, check, artIdx };
}

/* ---------- Modell → Datei ---------- */
async function writeModel(wb, st, opts = {}) {
  const calc = compute(st);
  const errs = [];
  if (st.members.length > M_LAST - M_FIRST + 1) errs.push('Zu viele Mitglieder (max. 150).');
  if (st.uebungen.length > U_LAST - U_FIRST + 1) errs.push('Zu viele Übungen (max. 300).');
  if (st.gutpunkte.length > G_LAST - G_FIRST + 1) errs.push('Zu viele Gutpunkte (max. 200).');
  if (errs.length) throw new Error(errs.join(' '));

  // Mitglieder
  const ms = await wb.sheet('Mitglieder');
  const mStyle = {}; for (const c of 'BCDEFGHIJKL') mStyle[c] = ms.styleOf(c + M_FIRST);
  for (let i = 0; i <= M_LAST - M_FIRST; i++) {
    const r = M_FIRST + i, m = st.members[i];
    const vals = m ? [m.nach, m.vor, m.zug, m.gruppe, m.ats, m.ma, m.eg, m.ch, m.funktion, m.reserve, m.bem] : Array(11).fill('');
    'BCDEFGHIJKL'.split('').forEach((c, k) => ms.set(c + r, vals[k], mStyle[c]));
  }
  // Übungen
  const us = await wb.sheet('Übungen');
  const uStyle = {}; for (const c of 'BCDEFGH') uStyle[c] = us.styleOf(c + U_FIRST);
  for (let i = 0; i <= U_LAST - U_FIRST; i++) {
    const r = U_FIRST + i, u = st.uebungen[i];
    const vals = u ? [u.datum, u.art, u.thema, u.zeit, u.gest, u.ort, u.bem] : Array(7).fill('');
    'BCDEFGH'.split('').forEach((c, k) => us.set(c + r, vals[k], uStyle[c]));
  }
  // Gutpunkte
  const gs = await wb.sheet('Gutpunkte');
  const gStyle = { B: gs.styleOf('B' + G_FIRST), C: gs.styleOf('C' + G_FIRST), G: gs.styleOf('G' + G_FIRST) };
  for (let i = 0; i <= G_LAST - G_FIRST; i++) {
    const r = G_FIRST + i, g = st.gutpunkte[i];
    gs.set('B' + r, g ? g.datum : '', gStyle.B); gs.set('C' + r, g ? g.kamerad : '', gStyle.C); gs.set('G' + r, g ? g.bem : '', gStyle.G);
  }
  // Einstellungen
  const es = await wb.sheet('Einstellungen');
  es.set('C5', st.settings.stunden); es.set('C6', st.settings.mindest); es.set('C7', st.settings.jahr); es.set('B11', st.settings.hinweis);
  // Kommando
  const ko = await wb.sheet('Kommando');
  for (const k of [...st.kommando.beauftragte, ...st.kommando.unterschriften]) {
    ko.set('A' + k.r, k.f); ko.set('B' + k.r, k.dg); ko.set('C' + k.r, k.nach); ko.set('D' + k.r, k.vor);
  }
  for (const f of st.kommando.fahrzeuge) ko.set('A' + f.r, f.name);

  // Anwesenheitsreiter: Kreuzerl an die berechnete Stelle, Namen/Daten als Zwischenwerte
  for (const def of SHEETS) {
    const L = calc.sheets[def.key];
    const doc = await wb.sheet(def.name);
    for (let i = 0; i <= A_LAST - A_FIRST; i++) {
      const r = A_FIRST + i, m = L.rows[i];
      doc.setCached('B' + r, m ? m.nach : '');
      doc.setCached('C' + r, m ? m.vor : '');
    }
    for (let j = 0; j < A_COUNT; j++) {
      const col = L.cols[j], cl = numToCol(A_COL + j);
      const hadDate = isNum(doc.get(cl + '4'));   // bisheriger (zwischengespeicherter) Termin dieser Spalte
      doc.setCached(cl + '4', col ? col.date : '');
      if (!col) {
        // Spalten ohne Termin bleiben unverändert (wie im Makro, z. B. vorab Eingetragenes) – außer die Spalte hat
        // gerade ihren Termin verloren (Übung gelöscht/verschoben: die Kreuzerl sind schon in der richtigen Spalte)
        // oder es wird ein neues Jahr angelegt.
        if (opts.clearGrid || hadDate) for (let i = 0; i <= A_LAST - A_FIRST; i++) { const ref = cl + (A_FIRST + i); if (str(doc.get(ref)) !== '') doc.set(ref, ''); }
        continue;
      }
      for (let i = 0; i <= A_LAST - A_FIRST; i++) {
        const m = L.rows[i];
        const v = m ? st.kreuzerl[`${def.name}|${m.nach}|${m.vor}|${col.date}`] || '' : '';
        const ref = cl + (A_FIRST + i);
        const cur = doc.get(ref);
        if (lc(str(cur)) !== v) doc.set(ref, v);
      }
    }
  }

  // Kreuzerl-Speicher (gleiches Format wie das Makro)
  if (wb.has(SPEICHER)) {
    const sp = await wb.sheet(SPEICHER);
    const rows = new Map();
    const add = (r, ref, xml) => { if (!rows.has(r)) rows.set(r, []); rows.get(r).push([ref, xml]); };
    const s = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    const n = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`;
    ['Blatt', 'Nachname', 'Vorname', 'Datum', 'Wert'].forEach((h, i) => add(1, 'ABCDE'[i] + 1, s('ABCDE'[i] + 1, h)));
    add(1, 'G1', s('G1', 'Blatt')); add(1, 'H1', s('H1', 'Aufbau')); add(1, 'J1', s('J1', 'Mitglied')); add(1, 'K1', s('K1', 'Zeile'));
    const valid = new Set(SHEETS.map((d) => d.name));
    const entries = Object.entries(st.kreuzerl).filter(([k, v]) => v && valid.has(k.split('|')[0]));
    entries.sort();
    entries.forEach(([k, v], i) => {
      const [blatt, nach, vor, d] = k.split('|');
      const r = i + 2;
      add(r, 'A' + r, s('A' + r, blatt)); add(r, 'B' + r, s('B' + r, nach)); add(r, 'C' + r, s('C' + r, vor));
      add(r, 'D' + r, n('D' + r, +d)); add(r, 'E' + r, s('E' + r, v));
    });
    SHEETS.forEach((d, i) => { const r = i + 2; add(r, 'G' + r, s('G' + r, d.name)); add(r, 'H' + r, s('H' + r, calc.sheets[d.key].aufbau)); });
    for (let i = 0; i <= M_LAST - M_FIRST; i++) {
      const m = st.members[i], r = i + 2;
      if (m && m.nach.trim() !== '') { add(r, 'J' + r, s('J' + r, m.nach + '|' + m.vor)); add(r, 'K' + r, n('K' + r, M_FIRST + i)); }
    }
    for (const arr of rows.values()) arr.sort((a, b) => splitRef(a[0]).c - splitRef(b[0]).c);
    sp.replaceAll(rows);
    const last = Math.max(...rows.keys());
    sp.head = sp.head.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:K${last}"/>`);
  }
  return calc;
}

/* ---------- Änderungen mit Kreuzerl-Mitnahme ---------- */
function renameMemberKreuzerl(st, oldN, oldV, newN, newV) {
  if (oldN === newN && oldV === newV) return;
  const out = {};
  for (const [k, v] of Object.entries(st.kreuzerl)) {
    const p = k.split('|');
    if (p[1] === oldN && p[2] === oldV) { p[1] = newN; p[2] = newV; }
    out[p.join('|')] = v;
  }
  st.kreuzerl = out;
  for (const g of st.gutpunkte) if (eq(g.kamerad, oldN + ' ' + oldV)) g.kamerad = newN + ' ' + newV;
}
function moveDateKreuzerl(st, oldD, newD, sheetNames) {
  if (!isNum(oldD) || oldD === newD) return;
  const out = {};
  for (const [k, v] of Object.entries(st.kreuzerl)) {
    const p = k.split('|');
    if (+p[3] === oldD && sheetNames.includes(p[0]) && isNum(newD)) p[3] = String(newD);
    else if (+p[3] === oldD && sheetNames.includes(p[0]) && !isNum(newD)) continue;
    out[p.join('|')] = v;
  }
  st.kreuzerl = out;
}
/* Sortierung wie Makro "Nach Zug/Gruppe sortieren" */
function sortMembers(st) {
  const z1 = st.listen.zuege[0], z2 = st.listen.zuege[1];
  const key = (m) => {
    if (String(m.nach).trim() === '') return '9|9|9|~';
    const z = m.zug === z1 ? '1' : m.zug === z2 ? '2' : '8';
    const f = m.funktion;
    const p = f === 'Zugskommandant' || f === 'Kommandant' ? '1' : f === 'Gruppenkommandant' || f === 'Kommandant-Stv.' ? '2' : f === 'Gruppenkommandant-Stv.' ? '3' : '4';
    const g = f === 'Zugskommandant' ? '0' : str(m.gruppe) === '' ? '8' : str(m.gruppe);
    return `${z}|${g}|${p}|${(String(m.nach).trim() + ' ' + String(m.vor).trim()).toLowerCase()}`;
  };
  const idx = st.members.map((m, i) => ({ m, i, k: key(m) }));
  idx.sort((a, b) => xlCmp(a.k, b.k) || a.i - b.i);
  st.members = idx.map((x) => x.m);
}
/* Welche Anwesenheitsreiter zeigen eine Übung? */
function sheetsForUebung(st, u) {
  const A = st.listen.arten;
  let t = -1;
  for (let i = 0; i < A.length; i++) if (A[i] !== '' && eq(u.art, A[i])) { t = i; break; }
  return SHEETS.filter((d) => d.types.includes(t) || d.sonder.includes(t));
}
