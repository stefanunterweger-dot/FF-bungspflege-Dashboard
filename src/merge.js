'use strict';
/* =====================================================================
   Zusammenführen (3-Wege): base = Stand beim Öffnen, mine = Stand in der App,
   theirs = aktuelle Datei (z. B. inzwischen am PC geändert).
   Nur was in der App geändert wurde, wird über die aktuelle Datei gelegt.
   ===================================================================== */
const MFIELDS = ['nach', 'vor', 'zug', 'gruppe', 'ats', 'ma', 'eg', 'ch', 'funktion', 'reserve', 'bem'];
const UFIELDS = ['datum', 'art', 'thema', 'zeit', 'gest', 'ort', 'bem'];
const clone = (o) => JSON.parse(JSON.stringify(o));
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

let idSeq = 0;
const newId = (p) => p + Date.now().toString(36) + (idSeq++).toString(36);
/* stabile Kennungen für Zeilen (werden nicht in die Datei geschrieben) */
function assignIds(S) {
  S.members.forEach((m) => { if (!m._id) m._id = newId('m'); });
  S.uebungen.forEach((u) => { if (!u._id) u._id = newId('u'); });
}

function mergeModels(base, mine, theirs) {
  const R = clone(theirs);
  const rep = { kreuzerl: 0, gutpunkte: 0, members: 0, uebungen: 0, konflikte: [], fremd: 0 };
  const mKey = (m) => lc(m.nach) + '|' + lc(m.vor);

  /* ----- Mitglieder ----- */
  const baseById = new Map(base.members.map((m) => [m._id, m]));
  const mineById = new Map(mine.members.map((m) => [m._id, m]));
  const tIdx = new Map(); R.members.forEach((m, i) => { const k = mKey(m); if (!tIdx.has(k)) tIdx.set(k, i); });
  const renames = [];
  const removeT = new Set();
  for (const b of base.members) {
    const m = mineById.get(b._id);
    const ti = tIdx.get(mKey(b));
    const t = ti !== undefined ? R.members[ti] : null;
    if (!m) { if (t) { removeT.add(ti); rep.members++; } continue; }          // in der App gelöscht
    if (same(m, b)) { if (t) t._id = b._id; continue; }                         // unverändert
    rep.members++;
    if (!t) {                                                                   // in der Datei inzwischen gelöscht/umbenannt
      R.members.push(clone(m)); rep.konflikte.push(`${m.nach} ${m.vor}: in der Datei nicht mehr gefunden – wieder angelegt`); continue;
    }
    for (const f of MFIELDS) if (!same(m[f], b[f])) {
      if (!same(t[f], b[f]) && !same(t[f], m[f])) rep.konflikte.push(`${m.nach} ${m.vor}: „${f}“ wurde an beiden Stellen geändert – Wert aus der App genommen`);
      t[f] = m[f];
    }
    t._id = b._id;
    if (m.nach !== b.nach || m.vor !== b.vor) renames.push([b.nach, b.vor, m.nach, m.vor]);
  }
  R.members = R.members.filter((_, i) => !removeT.has(i));
  for (const m of mine.members) {
    if (baseById.has(m._id)) continue;                                          // neu in der App
    if (R.members.some((t) => mKey(t) === mKey(m))) continue;
    R.members.push(clone(m)); rep.members++;
  }
  // Reihenfolge (z. B. „sortieren“) aus der App übernehmen, wenn sie in der Datei unverändert war
  const order = (L) => L.map((m) => mKey(m)).join(';');
  if (order(theirs.members) === order(base.members) && order(mine.members) !== order(base.members)) {
    const pos = new Map(mine.members.map((m, i) => [m._id, i]));
    R.members.sort((a, b) => (pos.has(a._id) ? pos.get(a._id) : 1e6) - (pos.has(b._id) ? pos.get(b._id) : 1e6));
  }

  /* ----- Übungen ----- */
  const uKey = (u) => `${u.datum}|${lc(u.art)}|${lc(u.thema)}`;
  const baseU = new Map(base.uebungen.map((u) => [u._id, u]));
  const mineU = new Map(mine.uebungen.map((u) => [u._id, u]));
  const used = new Set();
  const findT = (b) => { for (let i = 0; i < R.uebungen.length; i++) if (!used.has(i) && uKey(R.uebungen[i]) === uKey(b)) { used.add(i); return i; } return -1; };
  const removeU = new Set(); const moves = [];
  for (const b of base.uebungen) {
    const m = mineU.get(b._id);
    const ti = findT(b);
    const t = ti >= 0 ? R.uebungen[ti] : null;
    if (!m) { if (t) { removeU.add(ti); rep.uebungen++; } continue; }
    if (same(m, b)) { if (t) t._id = b._id; continue; }
    rep.uebungen++;
    if (!t) { R.uebungen.push(clone(m)); rep.konflikte.push(`Übung ${fmtDate(m.datum)}: in der Datei geändert/gelöscht – Stand aus der App genommen`); continue; }
    for (const f of UFIELDS) if (!same(m[f], b[f])) t[f] = m[f];
    t._id = b._id;
    if (m.datum !== b.datum) moves.push([b, m]);
  }
  R.uebungen = R.uebungen.filter((_, i) => !removeU.has(i));
  for (const m of mine.uebungen) if (!baseU.has(m._id)) { R.uebungen.push(clone(m)); rep.uebungen++; }

  /* ----- Kreuzerl ----- */
  const keys = new Set([...Object.keys(base.kreuzerl), ...Object.keys(mine.kreuzerl), ...Object.keys(theirs.kreuzerl)]);
  const K = {};
  for (const k of keys) {
    const b = base.kreuzerl[k] || '', m = mine.kreuzerl[k] || '', t = theirs.kreuzerl[k] || '';
    let v = t;
    if (m !== b) {
      v = m; rep.kreuzerl++;
      if (t !== b && t !== m) rep.konflikte.push(`Kreuzerl ${k.split('|').slice(1, 3).join(' ')} am ${fmtDate(+k.split('|')[3])}: an beiden Stellen geändert – Wert aus der App genommen`);
    }
    if (v) K[k] = v;
  }
  R.kreuzerl = K;
  // Umbenennungen / Datumsänderungen aus der App auch auf Kreuzerl aus der Datei anwenden
  for (const [on, ov, nn, nv] of renames) renameMemberKreuzerl(R, on, ov, nn, nv);
  for (const [b, m] of moves) moveDateKreuzerl(R, b.datum, m.datum, sheetsForUebung(R, b).map((d) => d.name));

  /* ----- Gutpunkte ----- */
  const gKey = (g) => `${g.datum}|${lc(g.kamerad)}`;
  const bG = new Set(base.gutpunkte.map(gKey)), mG = new Map(mine.gutpunkte.map((g) => [gKey(g), g]));
  const del = new Set([...bG].filter((k) => !mG.has(k)));
  const before = R.gutpunkte.length;
  R.gutpunkte = R.gutpunkte.filter((g) => !del.has(gKey(g)));
  const have = new Set(R.gutpunkte.map(gKey));
  for (const [k, g] of mG) if (!bG.has(k) && !have.has(k)) { R.gutpunkte.push(clone(g)); rep.gutpunkte++; }
  rep.gutpunkte += before - R.gutpunkte.length + 0;
  for (const g of R.gutpunkte) { const m = mG.get(gKey(g)); const b = base.gutpunkte.find((x) => gKey(x) === gKey(g)); if (m && b && m.bem !== b.bem) g.bem = m.bem; }

  /* ----- Einstellungen / Kommando ----- */
  for (const f of Object.keys(mine.settings)) if (!same(mine.settings[f], base.settings[f])) R.settings[f] = mine.settings[f];
  for (const part of ['beauftragte', 'unterschriften', 'fahrzeuge']) {
    mine.kommando[part].forEach((m, i) => {
      const b = base.kommando[part][i], t = R.kommando[part][i];
      if (!b || !t) return;
      for (const f of Object.keys(m)) if (!same(m[f], b[f])) t[f] = m[f];
    });
  }
  R.warnings = [];
  assignIds(R);
  rep.fremd = Object.keys(K).length;
  rep.text = () => {
    const p = [];
    if (rep.kreuzerl) p.push(rep.kreuzerl + ' Kreuzerl');
    if (rep.gutpunkte) p.push(rep.gutpunkte + ' Gutpunkte');
    if (rep.members) p.push(rep.members + ' Mitglieder');
    if (rep.uebungen) p.push(rep.uebungen + ' Übungen');
    return p.length ? p.join(', ') : 'keine Änderungen';
  };
  return { S: R, rep };
}

/* aktuelle Datei mit dem Stand in der App zusammenführen → neue Bytes */
async function mergeWithFile(freshBytes, mine = APP.S) {
  const twb = await Workbook.open(freshBytes);
  const theirs = await readModel(twb);
  const { S, rep } = mergeModels(APP.base, mine, theirs);
  const wb = await Workbook.open(freshBytes);
  await writeModel(wb, S);
  const blob = await wb.build();
  return { S, rep, blob, changedElsewhere: !sameData(APP.base, theirs), warnings: theirs.warnings || [], layoutChanged: theirs.layoutChanged || [] };
}
function sameData(a, b) {
  const strip = (S) => JSON.stringify({ m: S.members.map((m) => MFIELDS.map((f) => m[f])), u: S.uebungen.map((u) => UFIELDS.map((f) => u[f])), g: S.gutpunkte, k: Object.entries(S.kreuzerl).sort(), s: S.settings, ko: S.kommando });
  return strip(a) === strip(b);
}
