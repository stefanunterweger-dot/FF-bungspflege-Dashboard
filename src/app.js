'use strict';
/* =====================================================================
   Oberfläche
   ===================================================================== */
const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const LOGOS_HTML = '__LOGOS_JS__';
const LOGO_SRC = [...LOGOS_HTML.matchAll(/src="([^"]+)"/g)].map((m) => m[1]); // [Wappen, Flamme]
const APP = {
  S: null, C: null, bytes: null, fileName: '', handle: null, lastModified: 0, dirty: false,
  view: 'start', sel: null, attMode: 'liste', attSheet: 'Z1', ausw: 'ja', memberQ: '', logos: {},
};

/* ---------- Gerät: Bearbeiten (PC) oder nur Ansehen (iPhone) ---------- */
const LSX = {
  get(k) { try { return localStorage.getItem(k) || ''; } catch { return ''; } },
  set(k, v) { try { if (v) localStorage.setItem(k, v); else localStorage.removeItem(k); } catch { /* egal */ } },
};
// Direkt in eine Datei schreiben können nur Edge/Chrome am PC. iPhone/iPad (Safari) können das nicht.
const CAN_WRITE = typeof window.showOpenFilePicker === 'function';
function deviceMode() { const m = LSX.get('ub.mode'); return m === 'edit' || m === 'view' ? m : (CAN_WRITE ? 'edit' : 'view'); }
function applyMode() { APP.readOnly = deviceMode() === 'view'; document.body.classList.toggle('ro', APP.readOnly); }
function excelHref() { const l = LSX.get('ub.excelLink').trim(); return /^https?:\/\//i.test(l) ? 'ms-excel:ofe|u|' + l : 'ms-excel://'; }
function excelBtn(label = 'In Excel eintragen', cls = 'btn pri') { return `<a class="${cls}" href="${esc(excelHref())}">${IC.file} ${esc(label)}</a>`; }
function roGuard() { if (!APP.readOnly) return false; roInfo(); return true; }
function roInfo() {
  dialog('Eintragen in der Excel-App', `
    <p style="margin-top:0">Auf diesem Gerät ist die App im Modus <b>„Ansehen &amp; Drucken“</b>. Am iPhone kann eine Web-App nicht direkt ins OneDrive speichern – deshalb wird hier in der <b>Excel-App</b> eingetragen. Die speichert automatisch direkt in die Datei im OneDrive.</p>
    <ol class="small" style="padding-left:18px;line-height:1.5"><li>„In Excel öffnen“ tippen (oder die Excel-App öffnen und <b>Jahresplan</b> unter „Angeheftet“/„Zuletzt verwendet“ wählen).</li>
    <li>Unten den Reiter wählen (z. B. <b>1. Zug</b>, <b>Atemschutzträger</b>), in der Spalte der Übung <b>x</b>, <b>e</b> oder <b>g</b> aus der Auswahlliste wählen.</li>
    <li>Gäste im Reiter <b>Gutpunkte</b> eintragen (Datum + Kamerad).</li>
    <li>Mitglieder und Übungen bitte nur am PC ändern.</li></ol>
    <p class="mut small">Danach hier oben „Neu öffnen“ – dann zeigt die App den neuen Stand mit allen Auswertungen.</p>`,
    `${excelBtn('In Excel öffnen')}<span class="grow"></span><button class="btn" data-a="dlg-close">OK</button>`);
}
const fmtStamp = (ms) => { if (!ms) return '–'; const d = new Date(ms); return d.toLocaleDateString('de-AT', { day: '2-digit', month: '2-digit', year: 'numeric' }) + ', ' + d.toLocaleTimeString('de-AT', { hour: '2-digit', minute: '2-digit' }); };
const hasMacros = async (bytesOrZip) => { try { const z = bytesOrZip.file ? bytesOrZip : await JSZip.loadAsync(bytesOrZip); return !!z.file('xl/vbaProject.bin'); } catch { return false; } };

/* Was früher in der App geändert, aber nie in die Datei geschrieben wurde (z. B. alter Stand am iPhone).
   Wird unter IDB 'pending' aufgehoben, bis „Liste verwerfen“ gedrückt wird, und gegen die geöffnete Datei abgeglichen:
   was dort schon steht, wird nicht mehr angezeigt. */
function pendingChanges(P = APP.pend, cur = APP.S) {
  if (!P || !P.base || !P.S) return null;
  const B = P.base, S = P.S, lines = [], todo = [];
  const mk = (m) => m.nach + '|' + m.vor;
  const inB = new Set(B.members.map(mk)), inS = new Set(S.members.map(mk));
  const dB = new Set(B.uebungen.filter((u) => isNum(u.datum)).map((u) => u.datum)), dS = new Set(S.uebungen.filter((u) => isNum(u.datum)).map((u) => u.datum));
  const keys = new Set([...Object.keys(B.kreuzerl), ...Object.keys(S.kreuzerl)]);
  for (const k of keys) {
    const b = B.kreuzerl[k] || '', m = S.kreuzerl[k] || '';
    if (b === m) continue;
    const [blatt, n, v, d] = k.split('|');
    if (!inB.has(n + '|' + v) || !inS.has(n + '|' + v) || !dB.has(+d) || !dS.has(+d)) continue; // Folge von Umbenennung/Verschiebung – unten als Strukturänderung
    if (cur && (cur.kreuzerl[k] || '') === m) continue;   // steht schon so in der Datei
    lines.push({ d: +d, t: `${fmtShort(+d)} · ${blatt} · ${n} ${v}: ${m ? m.toUpperCase() : 'leer'}${b ? ` (vorher ${b.toUpperCase()})` : ''}` });
  }
  const gk = (g) => `${g.datum}|${lc(g.kamerad)}`;
  const bg = new Set(B.gutpunkte.map(gk)), sg = new Set(S.gutpunkte.map(gk)), cg = new Set(cur ? cur.gutpunkte.map(gk) : []);
  const known = (name) => B.members.some((m) => eq(m.nach + ' ' + m.vor, name)) && S.members.some((m) => eq(m.nach + ' ' + m.vor, name));
  for (const g of S.gutpunkte) if (!bg.has(gk(g)) && known(g.kamerad) && !cg.has(gk(g))) lines.push({ d: N(g.datum), t: `${fmtShort(g.datum)} · Gutpunkt · ${g.kamerad}: neu` });
  for (const g of B.gutpunkte) if (!sg.has(gk(g)) && known(g.kamerad) && (!cur || cg.has(gk(g)))) lines.push({ d: N(g.datum), t: `${fmtShort(g.datum)} · Gutpunkt · ${g.kamerad}: entfernt` });
  lines.sort((a, b) => a.d - b.d);
  // Strukturänderungen (nur am PC zu erledigen)
  const bm = new Map(B.members.filter((m) => m._id).map((m) => [m._id, m])), sm = new Map(S.members.filter((m) => m._id).map((m) => [m._id, m]));
  for (const [id, m] of sm) { const o = bm.get(id); if (o && (o.nach !== m.nach || o.vor !== m.vor)) todo.push(`Umbenennung ${o.nach} ${o.vor} → ${m.nach} ${m.vor}`); else if (!o && bm.size) todo.push(`Neues Mitglied ${m.nach} ${m.vor}`); }
  for (const [id, o] of bm) if (!sm.has(id) && sm.size) todo.push(`Mitglied ${o.nach} ${o.vor} gelöscht`);
  const bu = new Map(B.uebungen.filter((u) => u._id).map((u) => [u._id, u])), su = new Map(S.uebungen.filter((u) => u._id).map((u) => [u._id, u]));
  for (const [id, u] of su) { const o = bu.get(id); if (o && o.datum !== u.datum) todo.push(`Übung ${fmtDate(o.datum)} (${u.art}) → ${fmtDate(u.datum)} verschoben`); else if (!o && bu.size) todo.push(`Neue Übung ${fmtDate(u.datum)} (${u.art})`); }
  for (const [id, o] of bu) if (!su.has(id) && su.size) todo.push(`Übung ${fmtDate(o.datum)} (${o.art}) gelöscht`);
  return lines.length || todo.length ? { lines: lines.map((l) => l.t), todo } : null;
}
/* Ansehen-Modus: ungespeicherte Eintragungen aus einer alten Sitzung sicher beiseitelegen, statt sie zu verlieren */
async function stashPending(base, S, fileName) {
  if (!base || !S) return;
  const have = await IDB.get('pending');
  if (!have) await IDB.set('pending', { base, S, fileName, savedAt: Date.now() });
  APP.pend = have || { base, S, fileName };
}

/* ---------- Speicher im Browser (IndexedDB) – damit nichts verloren geht ---------- */
const IDB = {
  db: null,
  async open() {
    if (this.db) return this.db;
    this.db = await new Promise((res, rej) => {
      const r = indexedDB.open('ff-uebungsapp', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('kv');
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    return this.db;
  },
  async get(k) { try { const db = await this.open(); return await new Promise((res) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(undefined); }); } catch { return undefined; } },
  async set(k, v) { try { const db = await this.open(); await new Promise((res) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = res; t.onerror = res; }); } catch { /* egal */ } },
  async del(k) { try { const db = await this.open(); await new Promise((res) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').delete(k); t.oncomplete = res; t.onerror = res; }); } catch { /* egal */ } },
};
let persistTimer = null;
function persist() {
  clearTimeout(persistTimer);
  persistTimer = setTimeout(() => {
    IDB.set('session', { S: APP.S, base: APP.base, bytes: APP.bytes, fileName: APP.fileName, dirty: APP.dirty, lastModified: APP.lastModified, hasVba: APP.hasVba, handle: APP.handle || null, savedAt: Date.now() });
  }, 300);
}

function toast(msg, ms = 2600) {
  const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; document.body.appendChild(t);
  setTimeout(() => t.remove(), ms);
}
function recalc() { APP.C = compute(APP.S); }
function changed() { APP.pending = null; APP.dirty = true; recalc(); persist(); render(); }

/* ---------- Datei öffnen ---------- */
async function loadBytes(bytes, name, handle, lastModified) {
  const wb = await Workbook.open(bytes);
  const S = await readModel(wb);
  assignIds(S); APP.base = clone(S); APP.pending = null;
  APP.S = S; APP.bytes = bytes; APP.fileName = name; APP.handle = handle || null; APP.lastModified = lastModified || 0; APP.dirty = false;
  APP.hasVba = await hasMacros(wb.zip);
  await extractLogos(wb);
  recalc();
  APP.view = 'start'; APP.sel = null;
  persist();
  render();
  if (S.warnings.length) S.warnings.forEach((w) => toast(w, 6000));
  else toast(`Datei geladen: ${name} · Stand ${fmtStamp(APP.lastModified)}`, 3500);
}
/* Alle Wege zum Öffnen (Auswahl, Ablegen, „Öffnen mit“) laufen hier durch – ungespeicherte Eintragungen gehen nicht still verloren */
async function openBytes(bytes, name, handle, lastModified) {
  let old = null;
  if (APP.S && APP.dirty) old = { base: APP.base, S: APP.S, fileName: APP.fileName };
  else if (!APP.S) { const s = await IDB.get('session'); if (s && s.dirty && s.S) old = { base: s.base, S: s.S, fileName: s.fileName }; }
  if (old) {
    if (APP.readOnly) await stashPending(old.base, old.S, old.fileName);
    else if (!confirm(`In „${old.fileName}“ gibt es noch nicht gespeicherte Änderungen.\n\nBitte zuerst „Speichern“ – dabei wird automatisch mit dem aktuellen Stand der Datei zusammengeführt.\n\nTrotzdem jetzt öffnen und die Änderungen VERWERFEN?`)) return false;
  }
  await loadBytes(bytes, name, handle, lastModified);
  return true;
}
async function openFile() {
  try {
    if (window.showOpenFilePicker) {
      const [h] = await window.showOpenFilePicker({ types: [{ description: 'Excel mit Makros', accept: { 'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'] } }], excludeAcceptAllOption: false });
      const f = await h.getFile();
      await openBytes(await f.arrayBuffer(), f.name, h, f.lastModified);
      return;
    }
  } catch (e) { if (e && e.name === 'AbortError') return; console.warn(e); }
  $('#fileIn').click();
}
async function onFileInput(f) {
  if (!f) return;
  try { await openBytes(await f.arrayBuffer(), f.name, null, f.lastModified); }
  catch (e) { console.error(e); alert('Die Datei konnte nicht gelesen werden:\n' + e.message); }
}

/* ---------- Logos aus der Datei (Kopfgrafik der Druckblätter) ---------- */
async function extractLogos(wb) {
  APP.logos = {};
  try {
    const media = await wb.media();
    let banner = null, stamp = null;
    for (const m of media) {
      const bmp = await createImageBitmap(m.blob);
      const ratio = bmp.width / bmp.height;
      if (ratio > 5 && (!banner || bmp.height > banner.height)) banner = bmp;
      if (/\.jpe?g$/i.test(m.name) && ratio > 1.2 && ratio < 2) stamp = m.blob;
    }
    if (banner) {
      const h = banner.height, w = Math.round(h * 1.0);
      const crop = (x) => { const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d'); g.drawImage(banner, x, 0, w, h, 0, 0, w, h); return c.toDataURL('image/png'); };
      APP.logos.left = crop(Math.round(h * 0.02));
      APP.logos.right = crop(banner.width - w - Math.round(h * 0.02));
    }
    if (LOGO_SRC.length === 2) { APP.logos.left = LOGO_SRC[1]; APP.logos.right = LOGO_SRC[0]; }
    if (stamp) APP.logos.stamp = await new Promise((res) => { const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(stamp); });
  } catch (e) { console.warn('Logos', e); }
}

/* ---------- Speichern ---------- */
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.12';
async function buildBlob(S = APP.S) {
  const wb = await Workbook.open(APP.bytes);
  await writeModel(wb, S);
  return wb.build();
}
/* savedS = genau der Stand, der in die Datei geschrieben wurde. Was danach in der App dazukam, bleibt „nicht gespeichert“. */
async function savedDone(blob, savedS) {
  APP.bytes = await blob.arrayBuffer(); APP.base = clone(savedS || APP.S); APP.dirty = savedS ? !sameData(savedS, APP.S) : false; APP.pending = null;
  APP.hasVba = await hasMacros(APP.bytes);
  try { APP.S.orphanMarks = await scanOrphans(await Workbook.open(APP.bytes), compute(APP.S)); APP.base.orphanMarks = APP.S.orphanMarks; } catch { /* egal */ }
  recalc(); persist(); render();
}
const sameBytes = (a, b) => {
  if (!a || !b || a.byteLength !== b.byteLength) return false;
  const x = new Uint8Array(a), y = new Uint8Array(b);
  for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return false;
  return true;
};
function mergeMsg(rep, elsewhere) {
  let t = elsewhere ? `Die Datei war inzwischen woanders geändert – zusammengeführt. Aus der App übernommen: ${rep.text()}.` : `Übernommen: ${rep.text()}.`;
  if (rep.konflikte.length) t += `\n\nAn beiden Stellen geändert (Wert aus der App genommen):\n• ` + rep.konflikte.slice(0, 8).join('\n• ') + (rep.konflikte.length > 8 ? `\n• … und ${rep.konflikte.length - 8} weitere` : '');
  return t;
}
async function saveFile(mode) {
  if (!APP.S) return;
  // PC: direkt in die Datei. Wurde sie inzwischen geändert (z. B. am iPhone in Excel), erst zusammenführen und nachfragen.
  if (mode === 'direct' && APP.handle && APP.handle.createWritable) {
    if (!APP.hasVba && !confirm('In dieser Datei fehlen die Makros (Kreuzerl-Schutz, PDF-Knöpfe). Trotzdem speichern?')) return;
    APP.busy = true;
    try {
      let cur, fresh;
      try {
        if ((await APP.handle.queryPermission({ mode: 'readwrite' })) !== 'granted' && (await APP.handle.requestPermission({ mode: 'readwrite' })) !== 'granted') throw new Error('Keine Schreibberechtigung');
        cur = await APP.handle.getFile(); fresh = await cur.arrayBuffer();
      } catch (e) { console.warn(e); toast('Direktes Speichern nicht möglich – bitte „Abgleichen und speichern“ verwenden.', 5000); APP.busy = false; saveMenu(true); return; }
      if (!sameBytes(fresh, APP.bytes)) {
        // Die Datei ist nicht mehr die, die geöffnet wurde → zusammenführen
        let r, vbaOk; const snap = clone(APP.S);
        try { r = await mergeWithFile(fresh, snap); vbaOk = await hasMacros(fresh); }
        catch (e) { console.error(e); alert('Die aktuelle Datei konnte nicht gelesen werden:\n' + e.message); return; }
        if (!r.changedElsewhere && !r.warnings.length && vbaOk) { await writeChecked(r.blob, fresh, 'Gespeichert in „' + APP.fileName + '“ ✓', r.S, snap); return; }
        APP.pendingMerge = { r, fresh, snap };
        const warn = r.warnings.length;
        dialog('Datei wurde inzwischen geändert', `
          <p style="margin-top:0">Die Datei wurde seit dem Öffnen woanders geändert (z. B. am iPhone in der Excel-App) – Stand jetzt: <b>${esc(fmtStamp(cur.lastModified))}</b>.</p>
          <p style="white-space:pre-line">${esc(mergeMsg(r.rep, r.changedElsewhere))}</p>
          ${warn ? `<div class="note err"><b>Bitte zuerst kontrollieren:</b> ${r.warnings.map(esc).join('<br>')}<br>Kreuzerl, die dort seit dem letzten Speichern am PC eingetragen wurden, können an anderer Stelle stehen. Am besten abbrechen, die Datei in Excel am PC (mit Makros) öffnen und prüfen.</div>`
            : '<p class="small mut">Beim Zusammenführen bleibt alles aus der aktuellen Datei erhalten; nur deine Änderungen aus der App werden darüber eingetragen.</p>'}
          ${vbaOk ? '' : '<div class="note err"><b>Achtung:</b> In der aktuellen Datei fehlen die Makros (Kreuzerl-Schutz, PDF-Knöpfe). Besser abbrechen und über den OneDrive-Versionsverlauf eine Version mit Makros wiederherstellen.</div>'}`,
          `<button class="btn" data-a="dlg-close">Abbrechen</button><span class="grow"></span><button class="btn ${warn || !vbaOk ? 'danger' : 'pri'}" data-a="save-merged">${warn || !vbaOk ? 'Trotzdem zusammenführen' : 'Zusammenführen und speichern'}</button>`);
        return;
      }
      let blob; const snap = clone(APP.S);
      try { blob = await buildBlob(snap); } catch (e) { console.error(e); alert('Speichern nicht möglich:\n' + e.message); return; }
      await writeChecked(blob, fresh, null, null, snap);
    } finally { APP.busy = false; }
    return;
  }
  const snap = clone(APP.S);
  let blob = APP.pending;
  if (!blob) { try { blob = await buildBlob(snap); } catch (e) { console.error(e); alert('Speichern nicht möglich:\n' + e.message); return; } }
  deliver(blob, mode, snap);
}
/* Schreibt nur, wenn die Datei noch genau den Inhalt „expected“ hat – sonst wird neu abgeglichen */
async function writeChecked(blob, expected, msg, newS, snap) {
  try {
    const now = await (await APP.handle.getFile()).arrayBuffer();
    if (!sameBytes(now, expected)) { toast('Die Datei wurde gerade nochmal geändert – es wird neu abgeglichen …', 4000); APP.busy = false; setTimeout(() => saveFile('direct'), 0); return false; }
  } catch { /* Lesen nicht möglich – Schreiben versuchen, Fehler kommt unten */ }
  try { const w = await APP.handle.createWritable(); await w.write(blob); await w.close(); }
  catch (e) {
    console.warn(e);
    alert('Die Datei konnte nicht gespeichert werden – wahrscheinlich ist sie gerade in Excel geöffnet.\n\nBitte die Datei in Excel schließen und dann nochmal „Speichern“ drücken. Deine Eintragungen bleiben in der App erhalten.\n\n(' + (e.name || '') + ' ' + (e.message || '') + ')');
    return false;
  }
  if (newS) {
    // Während des Schreibens in der App Geändertes nicht verlieren: auf das Ergebnis übertragen
    if (snap && !sameData(snap, APP.S)) APP.S = mergeModels(snap, APP.S, newS).S; else APP.S = newS;
  }
  try { APP.lastModified = (await APP.handle.getFile()).lastModified; } catch { APP.lastModified = Date.now(); }
  await savedDone(blob, newS || snap);
  toast(msg || 'Gespeichert in „' + APP.fileName + '“ ✓');
  return true;
}
async function deliver(blob, mode, snap) {
  const file = new File([blob], APP.fileName || 'Jahresplan.xlsm', { type: XLSM });
  if (APP.handle && !APP.pending) {
    // Am PC mit direktem Zugriff: das ist nur eine Kopie – die Datei selbst ist damit NICHT gespeichert
    const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = file.name.replace(/\.xlsm$/i, '') + '_Kopie.xlsm'; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
    toast('Kopie heruntergeladen – die Datei selbst ist noch nicht gespeichert.', 5000);
    return;
  }
  if (mode === 'share' && navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file] }); await savedDone(blob, snap); toast('Im Teilen-Menü „In Dateien sichern“ → OneDrive → „Ersetzen“.', 5000); return; }
    catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = file.name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  await savedDone(blob, snap);
  toast('Heruntergeladen: ' + file.name + ' – in OneDrive / Google Drive die alte Datei damit ersetzen.', 6000);
}
/* Handy: aktuelle Datei aus OneDrive wählen → zusammenführen → speichern */
async function onMergeInput(f) {
  if (!f) return;
  try {
    const r = await mergeWithFile(await f.arrayBuffer());
    APP.S = r.S; APP.pending = r.blob; APP.fileName = f.name; recalc(); render();
    const canShare = navigator.canShare && navigator.canShare({ files: [new File([r.blob], f.name, { type: XLSM })] });
    dialog('Abgeglichen ✓', `<p style="margin-top:0;white-space:pre-line">${esc(mergeMsg(r.rep, r.changedElsewhere))}</p>
      ${r.warnings.length ? `<div class="note err"><b>Bitte kontrollieren:</b> ${r.warnings.map(esc).join('<br>')}</div>` : ''}
      <p class="small mut">Jetzt in OneDrive sichern: im Teilen-Menü <b>„In Dateien sichern“</b> → OneDrive → denselben Ordner → <b>„Ersetzen“</b>.</p>`,
      `${canShare ? '<button class="btn pri" data-a="save-share">Teilen → OneDrive</button>' : ''}<span class="grow"></span><button class="btn ${canShare ? '' : 'pri'}" data-a="save-download">Herunterladen</button>`);
  } catch (e) { console.error(e); alert('Abgleich nicht möglich:\n' + e.message); }
  $('#mergeIn').value = '';
}
function saveMenu(noDirect) {
  const canDirect = !noDirect && APP.handle && APP.handle.createWritable;
  dialog('Speichern', `
    ${canDirect ? `<button class="btn pri block" data-a="save-direct" style="margin-bottom:8px">In „${esc(APP.fileName)}“ speichern</button>
      <p class="mut small">Wurde die Datei inzwischen woanders geändert, werden beide Stände automatisch zusammengeführt.</p>` : `
    <button class="btn pri block" data-a="save-merge" style="margin-bottom:6px">Abgleichen und speichern</button>
    <p class="mut small" style="margin-top:0">Du wählst die <b>aktuelle Datei aus OneDrive</b> – die App trägt nur deine Änderungen darüber ein. So gehen Eingaben vom PC oder einem anderen Handy nicht verloren.</p>`}
    <details class="small" style="margin-top:6px"><summary class="mut">Ohne Abgleich speichern</summary>
      <p class="mut">Nur verwenden, wenn die Datei sicher nirgends sonst geändert wurde – sonst gehen Änderungen von dort verloren.</p>
      <div class="row"><button class="btn sm" data-a="save-share">Teilen</button><button class="btn sm" data-a="save-download">Herunterladen</button></div></details>`, '');
}

/* ---------- Dialog ---------- */
function dialog(title, body, foot, onOpen) {
  const d = $('#dlg');
  d.innerHTML = `<div class="dlg-h"><h2>${esc(title)}</h2><button class="btn sm" data-a="dlg-close" aria-label="Schließen">✕</button></div><div class="dlg-b">${body}</div>${foot ? `<div class="dlg-f">${foot}</div>` : ''}`;
  if (!d.open) d.showModal();
  if (onOpen) onOpen(d);
}
function closeDlg() { const d = $('#dlg'); if (d.open) d.close(); }

/* ---------- Icons ---------- */
const svg = (d) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${d}</svg>`;
const IC = {
  start: svg('<path d="M3 10.5 12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>'),
  anw: svg('<rect x="8" y="2" width="8" height="4" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/>'),
  ueb: svg('<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18M8 14h.01M12 14h.01M16 14h.01M8 18h.01M12 18h.01M16 18h.01"/>'),
  mit: svg('<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/>'),
  mehr: svg('<circle cx="12" cy="12" r="1"/><circle cx="19" cy="12" r="1"/><circle cx="5" cy="12" r="1"/>'),
  gut: svg('<path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01z"/>'),
  ausw: svg('<path d="M3 3v18h18"/><path d="M18 17V9M13 17V5M8 17v-3"/>'),
  druck: svg('<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>'),
  einst: svg('<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/><circle cx="12" cy="12" r="3"/>'),
  save: svg('<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>'),
  chev: svg('<path d="m9 18 6-6-6-6"/>'),
  file: svg('<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7z"/><path d="M14 2v4a2 2 0 0 0 2 2h4M8 13h2M8 17h2M14 13h2M14 17h2"/>'),
};
const TITLES = { start: 'Übersicht', anw: 'Anwesenheit', ueb: 'Übungen', mit: 'Mitglieder', gut: 'Gutpunkte', ausw: 'Auswertung', druck: 'Drucken', einst: 'Einstellungen' };
const VIEWS = [
  ['start', 'Übersicht'], ['anw', 'Anwesenheit'], ['ueb', 'Übungen'], ['mit', 'Mitglieder'], ['gut', 'Gutpunkte'],
  ['ausw', 'Auswertung'], ['druck', 'Drucken / PDF'], ['einst', 'Einstellungen'],
];

/* ---------- Grundgerüst ---------- */
function render() {
  const S = APP.S, C = APP.C;
  document.body.classList.toggle('nofile', !S);
  const org = S ? orgName() : '';
  $('#hdrTitle').textContent = S && org ? 'FF ' + org : 'Übungsbuch';
  $('#hdrSub').innerHTML = !S ? '' : APP.readOnly ? `Ansehen · Stand ${esc(fmtStamp(APP.lastModified))}`
    : `${esc(APP.fileName)} · ${APP.dirty ? '<span class="dirty-dot"></span>nicht gespeichert' : 'Stand ' + esc(fmtStamp(APP.lastModified))}`;
  const sb = $('#btnSave');
  sb.classList.toggle('hidden', !S || APP.readOnly); sb.classList.toggle('dirty', !!APP.dirty);
  sb.innerHTML = `${IC.save}<span>Speichern</span>`;
  const bot = $('#bottom');
  if (!S) { bot.innerHTML = ''; $('#main').innerHTML = startScreen(); return; }
  if (APP.view === 'mehr') APP.view = 'start';
  const more = ['gut', 'ausw', 'druck', 'einst'].includes(APP.view);
  bot.innerHTML = [['start', 'Übersicht', IC.start], ['anw', 'Anwesenheit', IC.anw], ['ueb', 'Übungen', IC.ueb], ['mit', 'Mitglieder', IC.mit], ['mehr', 'Mehr', IC.mehr]]
    .map(([k, l, i]) => `<button data-a="${k === 'mehr' ? 'mehr' : 'go'}" data-v="${k}" class="${APP.view === k || (k === 'mehr' && more) ? 'on' : ''}">${i}<span>${l}</span></button>`).join('');
  const fn = { start: viewStart, anw: viewAnw, ueb: viewUeb, mit: viewMit, gut: viewGut, ausw: viewAusw, druck: viewDruck, einst: viewEinst }[APP.view] || viewStart;
  const aside = APP.view === 'ausw' && C.zuWenig.length ? `<span class="aside">${C.zuWenig.length} zu wenig</span>` : APP.view === 'start' ? `<span class="aside">${C.jahr}</span>` : '';
  // Scrollposition beim Neuzeichnen behalten (sonst springt die Liste beim Abhaken nach oben)
  const y = window.scrollY, tw = $('#main .tw'), twPos = tw ? [tw.scrollTop, tw.scrollLeft] : null;
  const pk = $('#picker'), pkLeft = pk ? pk.scrollLeft : null, selBefore = APP._selShown;
  $('#main').innerHTML = `<h1 class="page-title">${TITLES[APP.view] || ''}${aside}</h1>` + fn();
  window.scrollTo(0, y);
  const tw2 = $('#main .tw'); if (tw2 && twPos) { tw2.scrollTop = twPos[0]; tw2.scrollLeft = twPos[1]; }
  const pk2 = $('#picker'), on = $('#picker .on');
  if (pk2) {
    if (on && selBefore !== APP.sel) pk2.scrollLeft = on.offsetLeft - (pk2.clientWidth - on.offsetWidth) / 2; // nur waagrecht
    else if (pkLeft !== null) pk2.scrollLeft = pkLeft;
  }
  APP._selShown = APP.view === 'anw' ? APP.sel : undefined;
}

function startScreen() {
  return `<div class="hero">
    <div class="plaque">${LOGOS_HTML}</div>
    <div class="kicker">Freiwillige Feuerwehr</div>
    <h1>Übungsbuch</h1>
    <div class="sub">Mitglieder · Übungen · Anwesenheit · Auswertung</div>
  </div>
  <div class="start-card drop" id="drop">
    <button class="btn pri block" data-a="open">${IC.file} Excel-Datei öffnen</button>
    ${APP.readOnly
      ? `<p class="mut small" style="margin:0">Die <b>Jahresplan…xlsm</b> aus OneDrive wählen: Durchsuchen → OneDrive. Am iPhone zeigt die App Übersicht, Anwesenheit und Auswertungen und druckt PDFs. <b>Eingetragen wird in der Excel-App</b> – die speichert direkt ins OneDrive.</p>${excelBtn('Excel-App öffnen', 'btn block')}`
      : `<p class="mut small" style="margin:0">Die <b>.xlsm</b> aus dem OneDrive-Ordner wählen (oder hierher ziehen). Beim Speichern wird alles wieder direkt in dieselbe Datei geschrieben.</p>`}
    <div id="restore"></div>
  </div>
  <p class="start-foot mut small">Die Daten bleiben auf deinem Gerät – es wird nichts hochgeladen.</p>`;
}

/* ---------- Übersicht ---------- */
function artChip(u) { const t = APP.C.artIdx(u.art); return `<span class="chip c${t < 0 ? 10 : t}">${esc(u.art || '—')}</span>`; }
function dateBox(s, past) { if (!isNum(s)) return `<div class="datebox past"><b>?</b><span>ohne</span></div>`; const d = serialToDate(s); const mo = ['Jän', 'Feb', 'Mär', 'Apr', 'Mai', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'][d.getUTCMonth()]; return `<div class="datebox ${past ? 'past' : ''}"><b>${d.getUTCDate()}</b><span>${mo}</span></div>`; }
function uebungMarks(u) {
  let n = 0, todo = false; const sh = sheetsForUebung(APP.S, u);
  for (const d of sh) { const col = APP.C.sheets[d.key].cols.find((c) => c.u.row === u.row); if (col) n += col.marks.filter(Boolean).length; }
  if (sh.length && isNum(u.datum) && u.datum <= APP.C.today && n === 0) todo = true;
  return { n, todo, sheets: sh };
}
function viewStart() {
  const S = APP.S, C = APP.C;
  const ex = S.uebungen.map((u, i) => ({ ...u, row: i })).filter((u) => isNum(u.datum)).sort((a, b) => a.datum - b.datum);
  const next = ex.filter((u) => u.datum >= C.today).slice(0, 4);
  const todo = ex.filter((u) => uebungMarks(u).todo);
  const pfl = C.ex.length;
  let warn = S.warnings.map((w) => `<div class="note">${esc(w)}</div>`).join('');
  if (!APP.hasVba) warn = `<div class="note err"><b>Achtung: In dieser Datei fehlen die Makros</b> (Kreuzerl-Schutz, PDF-Knöpfe, Sortieren). Sie wurden wahrscheinlich von einem Programm beim Speichern entfernt. Bitte in OneDrive bei der Datei über „Versionsverlauf“ die letzte Version mit Makros wiederherstellen.</div>` + warn;
  if (APP.readOnly) {
    const pc = pendingChanges();
    warn = `<div class="card accent"><h2>Eintragen in der Excel-App</h2>
      <p class="small" style="margin-top:0">Auf diesem Gerät: <b>Ansehen &amp; Drucken</b>. Kreuzerl und Gutpunkte trägst du in der Excel-App ein – sie speichert direkt in die Datei im OneDrive. Danach hier <b>„Neu öffnen“</b>, dann siehst du den neuen Stand.</p>
      <p class="small mut">Geöffneter Stand: <b>${esc(fmtStamp(APP.lastModified))}</b></p>
      <div class="row">${excelBtn()}<button class="btn" data-a="open">Neu öffnen</button></div></div>`
      + (pc ? `<div class="card" style="border-left:5px solid var(--warning)"><h2>Noch nicht übertragen</h2>
      <p class="small" style="margin-top:0">Diese Eintragungen wurden früher in der App gemacht, aber nie in die Datei gespeichert${APP.pend.fileName ? ` (${esc(APP.pend.fileName)})` : ''}. Was schon in der Datei steht, verschwindet hier von selbst.</p>
      ${pc.lines.length ? `<p class="small"><b>In der Excel-App nachtragen:</b></p><div class="small" style="max-height:220px;overflow:auto;line-height:1.6">${pc.lines.map((l) => `<div>• ${esc(l)}</div>`).join('')}</div>` : ''}
      ${pc.todo.length ? `<p class="small"><b>Am PC erledigen:</b></p><div class="small" style="line-height:1.6">${pc.todo.map((l) => `<div>• ${esc(l)}</div>`).join('')}</div>` : ''}
      <div class="row" style="margin-top:10px"><button class="btn danger" data-a="ro-discard">Liste verwerfen</button></div></div>` : '')
      + warn;
  }
  const bad = C.check.filter((c) => !c.ok);
  return `${warn}
  <div class="kpis" style="margin-bottom:12px">
    <div class="kpi"><div class="v">${C.valid.length}</div><div class="l">Mitglieder</div></div>
    <div class="kpi"><div class="v">${ex.filter((u) => u.datum <= C.today).length} / ${ex.length}</div><div class="l">Termine bis heute</div></div>
    <div class="kpi"><div class="v">${pct(C.jaTotal.F)}</div><div class="l">Beteiligung bisher</div></div>
    <div class="kpi"><div class="v">${xround(C.jaTotal.H)}</div><div class="l">Stunden</div></div>
    <div class="kpi" data-a="go" data-v="ausw" style="cursor:pointer"><div class="v" style="color:${C.zuWenig.length ? 'var(--brand-ink)' : 'var(--success-ink)'}">${C.zuWenig.length}</div><div class="l">Zu wenig Übungen</div></div>
  </div>
  ${todo.length ? `<div class="card"><h2>Noch nicht abgehakt <span class="badge">${todo.length}</span></h2><div class="list">${todo.map((u) => uebLi(u, 'att')).join('')}</div></div>` : ''}
  <div class="card"><h2>Nächste Termine</h2>${next.length ? `<div class="list">${next.map((u) => uebLi(u, 'att')).join('')}</div>` : '<div class="empty">Keine weiteren Termine eingetragen.</div>'}</div>
  ${bad.length ? `<div class="card"><h2>Datencheck</h2>${bad.map((c) => `<div class="note err"><b>⚠ ${esc(c.label)}:</b> ${esc(c.msg)}</div>`).join('')}</div>` : `<div class="note ok">✓ Datencheck: alles in Ordnung.</div>`}
  <div class="card"><h2>Jahresauswertung</h2>${jaTable()}</div>`;
}
function uebLi(u, action) {
  const past = isNum(u.datum) && u.datum <= APP.C.today;
  const mk = uebungMarks(u);
  const info = [weekday(u.datum), fmtTime(u.zeit), u.thema, u.ort].filter(Boolean).join(' · ');
  return `<div class="li" data-a="${action === 'att' && mk.sheets.length ? 'att-open' : 'ueb-edit'}" data-i="${u.row}">${dateBox(u.datum, past)}
    <div class="main"><div class="t">${artChip(u)} ${mk.todo ? '<span class="chip red">offen</span>' : ''}</div><div class="s">${esc(info) || '&nbsp;'}</div></div>
    ${mk.sheets.length ? `<div class="mut small">${mk.n ? mk.n + ' ✓' : ''}</div>` : ''}</div>`;
}
function jaTable() {
  const C = APP.C;
  const tr = (r, b) => `<tr${b ? ' style="font-weight:700"' : ''}><td>${esc(r.label)}</td><td class="n">${r.pflichtige ?? ''}</td><td class="n">${r.C}</td><td class="n">${r.D}</td><td class="n">${r.E}</td><td class="n">${pct(r.F)}</td><td class="n">${pct(r.G)}</td><td class="n">${xround(r.H)}</td></tr>`;
  return `<div class="tw"><table class="t"><thead><tr><th>Bereich</th><th class="n">Pflichtig</th><th class="n">Geplant</th><th class="n">Bis heute</th><th class="n">Anwes.</th><th class="n">Bet. bisher</th><th class="n">Aufs Jahr</th><th class="n">Stunden</th></tr></thead>
  <tbody>${C.jaRows.map((r) => tr(r)).join('')}${tr({ label: 'Gesamt', pflichtige: '', ...C.jaTotal }, true)}</tbody></table></div>`;
}

/* ---------- Anwesenheit ---------- */
function attExercises() {
  return APP.S.uebungen.map((u, i) => ({ ...u, row: i })).filter((u) => isNum(u.datum) && sheetsForUebung(APP.S, u).length).sort((a, b) => a.datum - b.datum || a.row - b.row);
}
function defaultSel() {
  const ex = attExercises(); if (!ex.length) return null;
  const past = ex.filter((u) => u.datum <= APP.C.today);
  return (past.length ? past[past.length - 1] : ex[0]).row;
}
function viewAnw() {
  const C = APP.C;
  const ex = attExercises();
  const head = `<div class="row" style="margin-bottom:10px"><div class="seg"><button data-a="attmode" data-m="liste" class="${APP.attMode === 'liste' ? 'on' : ''}">Je Übung</button><button data-a="attmode" data-m="tabelle" class="${APP.attMode === 'tabelle' ? 'on' : ''}">Tabelle je Reiter</button></div></div>`;
  if (APP.attMode === 'tabelle') return head + attGrid();
  if (!ex.length) return head + '<div class="card empty">Noch keine Übungen mit Datum eingetragen. Zuerst im Bereich „Übungen“ die Termine anlegen.</div>';
  if (APP.sel === null || !ex.some((u) => u.row === APP.sel)) APP.sel = defaultSel();
  const u = { ...APP.S.uebungen[APP.sel], row: APP.sel };
  const picker = `<div class="picker" id="picker">${ex.map((e) => `<button class="pick ${e.row === APP.sel ? 'on' : ''} ${uebungMarks(e).todo ? 'todo' : ''}" data-a="att-sel" data-i="${e.row}"><div class="d">${fmtShort(e.datum)}</div><div class="a">${esc(e.art)}</div></button>`).join('')}</div>`;
  const sh = sheetsForUebung(APP.S, u);
  let body = '';
  let tx = 0, te = 0, tg = 0;
  for (const d of sh) {
    const L = C.sheets[d.key];
    const ci = L.cols.findIndex((c) => c.u.row === u.row);
    if (ci < 0) { body += `<div class="note err">Im Reiter „${esc(d.name)}“ ist kein Platz mehr für diese Übung (max. 40 Termine).</div>`; continue; }
    const col = L.cols[ci];
    const guest = d.zug !== undefined && !col.pflicht && col.other;
    const cnt = { x: 0, e: 0, g: 0 }; col.marks.forEach((v) => { if (cnt[v] !== undefined) cnt[v]++; });
    tx += cnt.x; te += cnt.e; tg += cnt.g;
    body += `<div class="card"><div class="sec-h"><h3>${esc(d.name)}${guest ? ' – Gäste' : ''}</h3><span class="grow"></span>
      <div class="counter"><span class="x">${cnt.x} da</span><span class="e">${cnt.e} entsch.</span>${cnt.g ? `<span class="g">${cnt.g} Gutp.</span>` : ''}<span>${L.rows.length}</span></div></div>
      ${guest ? `<p class="mut small" style="margin:0 0 6px">Übung des anderen Zugs – zählt nicht zum Soll, wird aber gutgeschrieben.</p>` : ''}
      ${L.rows.map((m, i) => attRow(d, m, col, col.marks[i], L.stats[i])).join('') || '<div class="empty">Niemand in diesem Bereich.</div>'}
    </div>`;
  }
  // Gäste als Gutpunkt (Atemschutz / Maschinisten / Einsatzgruppe)
  const t = C.artIdx(u.art);
  if ([T.AS, T.MA, T.EG, T.ASS, T.EGS].includes(t)) {
    const gps = C.gps.filter((g) => g.datum === u.datum && g.uebung && g.uebung.row === u.row);
    body += `<div class="card"><div class="sec-h"><h3>Gäste (Gutpunkte)</h3><span class="grow"></span>${APP.readOnly ? '' : `<button class="btn sm" data-a="gp-add" data-d="${u.datum}">+ Gast eintragen</button>`}</div>
      <p class="mut small" style="margin:0 0 6px">Kameraden, die nicht in diesem Bereich eingeteilt sind – zählt in ihrem Zug als besuchte Übung.</p>
      ${gps.length ? gps.map((g) => `<div class="att"><div class="nm"><div class="t">${esc(g.kamerad)}</div><div class="s">${esc(g.zug || '')} · zählt: ${esc(g.zaehlt)}</div></div>${APP.readOnly ? '' : `<button class="btn sm danger" data-a="gp-del" data-i="${g.row}">Entfernen</button>`}</div>`).join('') : '<div class="mut small">Keine Gäste.</div>'}</div>`;
  }
  const past = u.datum <= C.today;
  return head + picker + `<div class="card" style="border-left:4px solid var(--brand-ink)">
    <div class="row"><div class="grow"><div style="font-size:18px;font-weight:800">${weekday(u.datum)}, ${fmtDate(u.datum)} ${u.zeit !== '' ? '· ' + esc(fmtTime(u.zeit)) : ''}</div>
    <div class="mut">${artChip(u)} ${esc([u.thema, u.gest, u.ort].filter(Boolean).join(' · '))}</div></div>
    <button class="btn sm" data-a="ueb-edit" data-i="${u.row}">${APP.readOnly ? 'Details' : 'Bearbeiten'}</button></div>
    ${!past ? '<div class="note" style="margin:10px 0 0">Diese Übung liegt in der Zukunft – Kreuzerl zählen erst ab dem Übungstag.</div>' : ''}
    <div class="counter" style="margin-top:10px"><span class="x">${tx} da</span><span class="e">${te} entschuldigt</span>${tg ? `<span class="g">${tg} Gutpunkt</span>` : ''}</div>
    ${APP.readOnly
      ? `<div class="row" style="margin-top:10px"><span class="mut small grow">Nur ansehen – eingetragen wird in der Excel-App (Reiter ${esc(sh.map((d) => d.name).join(' / '))}).</span>${excelBtn('In Excel eintragen', 'btn sm pri')}</div>`
      : '<p class="mut small" style="margin:8px 0 0">Tippen: <b>X</b> = da · <b>E</b> = entschuldigt · <b>G</b> = Gutpunkt · nochmal tippen = leer (nicht da)</p>'}
  </div>` + body;
}
function attRow(d, m, col, v, s) {
  const k = `${d.name}|${m.nach}|${m.vor}|${col.date}`;
  const sub = [s && isNum(s.H) ? 'Beteiligung ' + pct(s.H) : s && s.res ? 'Reserve / 65+' : '', d.zug !== undefined && str(m.gruppe) ? 'Gruppe ' + m.gruppe : '', m.funktion].filter(Boolean).join(' · ');
  return `<div class="att ${s && s.res ? 'res' : ''}"><div class="nm"><div class="t">${esc(m.nach)} ${esc(m.vor)}</div><div class="s">${esc(sub)}</div></div>
    <div class="marks">${['x', 'e', 'g'].map((c) => `<button class="${c} ${v === c ? 'on' : ''}" data-a="mark" data-k="${esc(k)}" data-v="${c}" aria-label="${c}">${c.toUpperCase()}</button>`).join('')}</div></div>`;
}
function attGrid() {
  const C = APP.C;
  const L = C.sheets[APP.attSheet];
  const sel = `<div class="row" style="margin-bottom:10px"><select class="search" style="max-width:320px" data-a="attsheet">${SHEETS.map((d) => `<option value="${d.key}" ${d.key === APP.attSheet ? 'selected' : ''}>${esc(d.name)}</option>`).join('')}</select>
    <span class="mut small">Soll (Jahr): <b>${L.sollYear}</b> · bis heute: <b>${L.sollToday}</b> · Übungspflichtig: <b>${L.ja.pflichtige}</b></span></div>`;
  if (!L.cols.length) return sel + '<div class="card empty">Keine Termine in diesem Reiter.</div>';
  const th = L.cols.map((c) => `<th class="dc ${c.other ? 'oth' : ''} ${c.sonder ? 'son' : ''}" title="${esc(c.art + ' ' + (c.thema || ''))}">${fmtShort(c.date)}</th>`).join('');
  const rows = L.rows.map((m, i) => {
    const s = L.stats[i];
    return `<tr><td class="nm" style="${s.res ? 'color:var(--success-ink)' : ''}">${esc(m.nach)} ${esc(m.vor)}</td><td class="n">${s.E}</td><td class="n">${s.F}</td><td class="n">${s.G}</td><td class="n">${pct(s.H)}</td>
      ${L.cols.map((c) => { const v = c.marks[i]; return `<td class="m ${v}" data-a="cycle" data-k="${esc(`${L.def.name}|${m.nach}|${m.vor}|${c.date}`)}">${v.toUpperCase()}</td>`; }).join('')}</tr>`;
  }).join('');
  return sel + `<div class="tw"><table class="t grid"><thead><tr><th class="nm">Name</th><th class="n">Soll</th><th class="n">Teiln.</th><th class="n">Ent.</th><th class="n">Bet.</th>${th}</tr></thead><tbody>${rows}
    <tr><td class="nm mut">Teilnehmer</td><td></td><td></td><td></td><td></td>${L.cols.map((c) => `<td class="n mut" style="text-align:center">${c.teilnehmer}</td>`).join('')}</tr></tbody></table></div>
    <p class="mut small">${APP.readOnly ? 'Nur ansehen.' : 'Zelle antippen: leer → X → E → G → leer.'} Rote Datumsköpfe = Übung des anderen Zugs, grün = Sonderübung.</p>`;
}
function setMark(k, v) {
  if (v) APP.S.kreuzerl[k] = v; else delete APP.S.kreuzerl[k];
  changed();
}

/* ---------- Übungen ---------- */
function viewUeb() {
  const S = APP.S;
  const list = S.uebungen.map((u, i) => ({ ...u, row: i }));
  const withDate = list.filter((u) => isNum(u.datum)).sort((a, b) => a.datum - b.datum || a.row - b.row);
  const noDate = list.filter((u) => !isNum(u.datum));
  const months = {};
  for (const u of withDate) { const d = serialToDate(u.datum); const k = d.getUTCFullYear() * 100 + d.getUTCMonth(); (months[k] = months[k] || []).push(u); }
  const MN = ['Jänner', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
  return `<div class="row" style="margin-bottom:12px">${APP.readOnly ? '' : '<button class="btn pri" data-a="ueb-new">+ Neue Übung</button>'}<span class="mut small grow">${withDate.length} Termine · ${S.uebungen.length}/300 Zeilen</span></div>
  ${noDate.length ? `<div class="card"><h2>Ohne Datum (zählen nirgends)</h2><div class="list">${noDate.map((u) => uebLi(u, 'edit')).join('')}</div></div>` : ''}
  ${Object.keys(months).map((k) => `<div class="card"><h2>${MN[k % 100]} ${Math.floor(k / 100)}</h2><div class="list">${months[k].map((u) => uebLi(u, 'edit')).join('')}</div></div>`).join('') || '<div class="card empty">Noch keine Übungen.</div>'}`;
}
function uebForm(i) {
  const S = APP.S, isNew = i === undefined || i === null;
  const u = isNew ? { datum: '', art: '', thema: '', zeit: '', gest: '', ort: '', bem: '' } : S.uebungen[i];
  const mk = !isNew ? uebungMarks({ ...u, row: i }) : { n: 0 };
  const arten = S.listen.arten.filter(Boolean);
  const ro = APP.readOnly;
  dialog(isNew ? 'Neue Übung' : ro ? 'Übung' : 'Übung bearbeiten', `<fieldset class="form" ${ro ? 'disabled' : ''}>
    <div class="f2"><div class="f"><label>Datum</label><input type="date" id="fDatum" value="${serialToIso(u.datum)}"></div>
    <div class="f"><label>Uhrzeit</label><input id="fZeit" value="${esc(fmtTime(u.zeit))}" placeholder="18:00 oder ganztags"></div></div>
    <div class="f"><label>Übungsart</label><select id="fArt"><option value=""></option>${arten.map((a) => `<option ${eq(a, u.art) ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select></div>
    <div class="f"><label>Thema / Anmerkung</label><input id="fThema" value="${esc(u.thema)}"></div>
    <div class="f"><label>Übungsgestaltung</label><input id="fGest" value="${esc(u.gest)}"></div>
    <div class="f2"><div class="f"><label>Ort</label><input id="fOrt" value="${esc(u.ort)}"></div><div class="f"><label>Bemerkung</label><input id="fBem" value="${esc(u.bem)}"></div></div>
    ${mk.n ? `<div class="note">Bei dieser Übung sind schon ${mk.n} Kreuzerl eingetragen. Ändert sich das Datum, wandern sie mit.</div>` : ''}
    <p class="mut small">Sonstiger Termin = nur im Jahresplan (keine Anwesenheit). Sonderübungen zählen nicht zum Soll, werden aber gutgeschrieben.</p></fieldset>
    ${ro ? '<p class="mut small">Übungen bitte am PC ändern.</p>' : ''}`,
    ro ? '<span class="grow"></span><button class="btn" data-a="dlg-close">Schließen</button>'
      : `${!isNew ? `<button class="btn danger" data-a="ueb-del" data-i="${i}">Löschen</button>` : ''}<span class="grow"></span><button class="btn" data-a="dlg-close">Abbrechen</button><button class="btn pri" data-a="ueb-save" data-i="${isNew ? '' : i}">Speichern</button>`);
}
function uebSave(i) {
  const S = APP.S;
  const datum = isoToSerial($('#fDatum').value);
  const u = { datum, art: $('#fArt').value, thema: $('#fThema').value.trim(), zeit: parseTime($('#fZeit').value), gest: $('#fGest').value.trim(), ort: $('#fOrt').value.trim(), bem: $('#fBem').value.trim() };
  if (u.datum === '' && !confirm('Ohne Datum zählt die Übung nirgends. Trotzdem speichern?')) return;
  if (u.art === '' && !confirm('Ohne Übungsart erscheint die Übung nirgends. Trotzdem speichern?')) return;
  if (i === '' || i === undefined) {
    if (S.uebungen.length >= 300) { alert('Maximal 300 Übungen.'); return; }
    u._id = newId('u'); S.uebungen.push(u);
  } else {
    const old = S.uebungen[+i];
    const oldSheets = sheetsForUebung(S, old).map((d) => d.name);
    // Kreuzerl wandern mit, wenn sich das Datum ändert (nur wenn keine andere Übung dieses Reiters am alten Datum liegt)
    if (old.datum !== u.datum && isNum(old.datum)) {
      const other = S.uebungen.some((x, j) => j !== +i && x.datum === old.datum && sheetsForUebung(S, x).some((d) => oldSheets.includes(d.name)));
      if (!other) moveDateKreuzerl(S, old.datum, u.datum, oldSheets);
      for (const g of S.gutpunkte) if (g.datum === old.datum && isNum(u.datum)) g.datum = u.datum;
    }
    u._id = old._id; S.uebungen[+i] = u;
  }
  closeDlg(); changed(); toast('Übung gespeichert');
}
function uebDel(i) {
  const S = APP.S, u = S.uebungen[i];
  const mk = uebungMarks({ ...u, row: i });
  if (!confirm(`Übung ${fmtDate(u.datum)} (${u.art}) löschen?${mk.n ? `\n\nAchtung: ${mk.n} Kreuzerl dieser Übung gehen verloren.` : ''}`)) return;
  if (mk.n && isNum(u.datum)) moveDateKreuzerl(S, u.datum, '', sheetsForUebung(S, u).map((d) => d.name));
  S.uebungen.splice(i, 1);
  closeDlg(); changed();
}

/* ---------- Mitglieder ---------- */
function viewMit() {
  const S = APP.S, C = APP.C;
  const q = lc(APP.memberQ);
  const list = S.members.map((m, i) => ({ ...m, i })).filter((m) => !q || lc(`${m.nach} ${m.vor} ${m.zug} ${m.funktion} ${m.bem}`).includes(q));
  const groups = {};
  for (const m of list) { const k = m.zug || 'Kommando / ohne Zug'; (groups[k] = groups[k] || []).push(m); }
  const kam = Object.fromEntries(C.kam.map((k) => [k.m.row, k]));
  const tags = (m) => [eq(m.ats, 'Ja') ? 'ATS' : '', eq(m.ma, 'Ja') ? 'MA' : '', eq(m.eg, 'Ja') ? 'EG' : '', eq(m.ch, 'Ja') ? 'Charge' : '', eq(m.reserve, 'Ja') ? 'Reserve' : ''].filter(Boolean);
  return `<div class="row" style="margin-bottom:10px">${APP.readOnly ? '' : '<button class="btn pri" data-a="mit-new">+ Neuer Kamerad</button><button class="btn" data-a="mit-sort">Nach Zug/Gruppe sortieren</button>'}<span class="mut small grow">${C.valid.length} Mitglieder</span></div>
  <input class="search" placeholder="Suchen…" value="${esc(APP.memberQ)}" data-a="mit-q" style="margin-bottom:12px">
  ${Object.entries(groups).map(([g, ms]) => `<div class="card"><h2>${esc(g)} <span class="mut" style="font-weight:400">(${ms.length})</span></h2><div class="list">${ms.map((m) => {
    const k = kam[m.i];
    const sub = [str(m.gruppe) ? 'Gruppe ' + m.gruppe : '', m.funktion, ...tags(m), m.bem].filter(Boolean).join(' · ');
    return `<div class="li" data-a="mit-edit" data-i="${m.i}"><div class="main"><div class="t" style="${eq(m.reserve, 'Ja') ? 'color:var(--success-ink)' : ''}">${esc(m.nach)} ${esc(m.vor)}</div><div class="s">${esc(sub)}</div></div>
      ${k && isNum(k.T) ? `<span class="chip ${k.color === 2 ? 'red' : k.color === 1 ? 'yel' : 'grn'}">${pct(k.T)}</span>` : ''}</div>`;
  }).join('')}</div></div>`).join('') || '<div class="card empty">Keine Treffer.</div>'}`;
}
function mitForm(i) {
  const S = APP.S, isNew = i === undefined || i === null;
  const m = isNew ? { nach: '', vor: '', zug: '', gruppe: '', ats: 'Nein', ma: 'Nein', eg: 'Nein', ch: 'Nein', funktion: '', reserve: 'Nein', bem: '' } : S.members[i];
  const k = !isNew ? APP.C.kam.find((x) => x.m.row === +i) : null;
  const fk = S.listen.funktionen.includes(m.funktion) || m.funktion === '' ? S.listen.funktionen : [...S.listen.funktionen, m.funktion];
  const cb = (id, label, v) => `<label><input type="checkbox" id="${id}" ${eq(v, 'Ja') ? 'checked' : ''}> ${label}</label>`;
  const ro = APP.readOnly;
  dialog(isNew ? 'Neuer Kamerad' : ro ? 'Kamerad' : 'Kamerad bearbeiten', `<fieldset class="form" ${ro ? 'disabled' : ''}>
    <div class="f2"><div class="f"><label>Nachname</label><input id="mNach" value="${esc(m.nach)}" autocomplete="off"></div><div class="f"><label>Vorname</label><input id="mVor" value="${esc(m.vor)}" autocomplete="off"></div></div>
    <div class="f2"><div class="f"><label>Zug</label><select id="mZug"><option value="">– ohne Zug (Kommando) –</option>${S.listen.zuege.filter(Boolean).map((z) => `<option ${eq(z, m.zug) ? 'selected' : ''}>${esc(z)}</option>`).join('')}</select></div>
    <div class="f"><label>Gruppe</label><select id="mGr"><option value=""></option>${[1, 2, 3].map((g) => `<option ${str(m.gruppe) === String(g) ? 'selected' : ''}>${g}</option>`).join('')}</select></div></div>
    <div class="tg">${cb('mAts', 'Atemschutzträger', m.ats)}${cb('mMa', 'Maschinist', m.ma)}${cb('mEg', 'Einsatzgruppe', m.eg)}${cb('mCh', 'Charge', m.ch)}${cb('mRes', 'Reserve / 65+', m.reserve)}</div>
    <div class="f"><label>Funktion</label><select id="mFkt"><option value=""></option>${fk.map((f) => `<option ${f === m.funktion ? 'selected' : ''}>${esc(f)}</option>`).join('')}</select></div>
    <div class="f"><label>Bemerkung</label><input id="mBem" value="${esc(m.bem)}" placeholder="z. B. ausgetreten 2027"></div></fieldset>
    ${k && !k.res ? `<div class="note ${k.color === 2 ? 'err' : k.color === 1 ? '' : 'ok'}">Beteiligung gesamt: <b>${pct(k.T)}</b> · Übungen gesamt: ${k.N} · ${esc(k.U)}</div>` : ''}
    ${ro ? '<p class="mut small">Mitglieder bitte am PC ändern.</p>' : !isNew ? '<p class="mut small">Ausgetretene am besten nicht löschen, sondern in „Bemerkung“ vermerken. Namensänderungen nehmen Kreuzerl und Gutpunkte mit.</p>' : ''}`,
    ro ? '<span class="grow"></span><button class="btn" data-a="dlg-close">Schließen</button>'
      : `${!isNew ? `<button class="btn danger" data-a="mit-del" data-i="${i}">Löschen</button>` : ''}<span class="grow"></span><button class="btn" data-a="dlg-close">Abbrechen</button><button class="btn pri" data-a="mit-save" data-i="${isNew ? '' : i}">Speichern</button>`);
}
function mitSave(i) {
  const S = APP.S;
  const yn = (id) => ($('#' + id).checked ? 'Ja' : 'Nein');
  const m = {
    nach: $('#mNach').value.trim(), vor: $('#mVor').value.trim(), zug: $('#mZug').value, gruppe: $('#mGr').value === '' ? '' : +$('#mGr').value,
    ats: yn('mAts'), ma: yn('mMa'), eg: yn('mEg'), ch: yn('mCh'), funktion: $('#mFkt').value, reserve: yn('mRes'), bem: $('#mBem').value.trim(),
  };
  if (!m.nach) { alert('Bitte einen Nachnamen eingeben.'); return; }
  const dup = S.members.some((x, j) => String(j) !== String(i) && eq(x.nach, m.nach) && eq(x.vor, m.vor));
  if (dup) { alert('Diesen Namen gibt es schon. Namen müssen eindeutig sein (z. B. Vorname mit „jun.“ ergänzen).'); return; }
  if (i === '' || i === undefined) {
    if (S.members.length >= 150) { alert('Maximal 150 Mitglieder.'); return; }
    m._id = newId('m'); S.members.push(m);
  } else {
    const old = S.members[+i];
    renameMemberKreuzerl(S, old.nach, old.vor, m.nach, m.vor);
    m._id = old._id; S.members[+i] = m;
  }
  closeDlg(); changed(); toast('Gespeichert');
}
function mitDel(i) {
  const S = APP.S, m = S.members[i];
  if (!confirm(`${m.nach} ${m.vor} wirklich löschen?\n\nSeine Kreuzerl und Gutpunkte werden ebenfalls entfernt. Für Ausgetretene besser nur „Bemerkung“ setzen.`)) return;
  for (const k of Object.keys(S.kreuzerl)) { const p = k.split('|'); if (p[1] === m.nach && p[2] === m.vor) delete S.kreuzerl[k]; }
  S.gutpunkte = S.gutpunkte.filter((g) => !eq(g.kamerad, m.nach + ' ' + m.vor));
  S.members.splice(i, 1);
  closeDlg(); changed();
}

/* ---------- Gutpunkte ---------- */
function viewGut() {
  const C = APP.C;
  const list = [...C.gps].sort((a, b) => N(b.datum) - N(a.datum));
  return `<div class="row" style="margin-bottom:10px">${APP.readOnly ? '' : '<button class="btn pri" data-a="gp-add">+ Gutpunkt</button>'}<span class="mut small grow">${list.length}/200</span></div>
  <div class="note small">Gutpunkt = ein Kamerad besucht eine Atemschutz-, Maschinisten- oder Einsatzgruppenübung, ohne in diesem Bereich eingeteilt zu sein. Zählt in seinem Zug als besuchte Übung. „Zählt = nein“: der Kamerad ist in dem Bereich – dann dort abhaken.</div>
  <div class="card">${list.length ? `<div class="list">${list.map((g) => `<div class="li" style="cursor:default">${dateBox(g.datum, true)}<div class="main"><div class="t">${esc(g.kamerad)}</div>
    <div class="s">${esc([g.art, g.zug, 'zählt: ' + (g.zaehlt || '–'), g.bem].filter(Boolean).join(' · '))}</div></div>
    ${g.zaehlt !== 'ja' ? `<span class="chip red">${esc(g.zaehlt || '?')}</span>` : ''}${APP.readOnly ? '' : `<button class="btn sm danger" data-a="gp-del" data-i="${g.row}">✕</button>`}</div>`).join('')}</div>` : '<div class="empty">Keine Gutpunkte.</div>'}</div>`;
}
function gpForm(datum) {
  const S = APP.S, C = APP.C;
  const ex = C.ex.filter((u) => [T.AS, T.MA, T.EG, T.ASS, T.EGS].includes(u.t)).sort((a, b) => a.datum - b.datum);
  const exSel = datum !== undefined && datum !== '' ? +datum : (ex.filter((u) => u.datum <= C.today).pop() || ex[0] || {}).datum;
  const u = ex.find((e) => e.datum === exSel);
  const flag = u ? (u.t === T.AS || u.t === T.ASS ? 'ats' : u.t === T.MA ? 'ma' : 'eg') : null;
  const already = new Set(C.gps.filter((g) => g.datum === exSel).map((g) => lc(g.kamerad)));
  const cand = C.valid.filter((m) => !flag || !eq(m[flag], 'Ja')).filter((m) => !already.has(lc(m.x))).sort((a, b) => xlCmp(a.x, b.x));
  dialog('Gast / Gutpunkt eintragen', `
    <div class="f"><label>Übung</label><select id="gUeb" data-a="gp-ueb">${ex.map((e) => `<option value="${e.datum}" ${e.datum === exSel ? 'selected' : ''}>${fmtDate(e.datum)} – ${esc(e.art)}</option>`).join('')}</select></div>
    <div class="f"><label>Kamerad (nicht in diesem Bereich)</label><input class="search" id="gQ" placeholder="Suchen…" autocomplete="off"></div>
    <div class="list" id="gList" style="max-height:45vh;overflow:auto">${cand.map((m) => `<label class="li" data-n="${esc(lc(m.x))}"><input type="checkbox" value="${esc(m.x)}" style="width:20px;height:20px;accent-color:var(--brand-ink)"><div class="main"><div class="t">${esc(m.x)}</div><div class="s">${esc(m.zug || 'Kommando')}</div></div></label>`).join('')}</div>`,
    `<span class="grow"></span><button class="btn" data-a="dlg-close">Abbrechen</button><button class="btn pri" data-a="gp-save">Eintragen</button>`,
    (d) => { $('#gQ', d).addEventListener('input', (e) => { const q = lc(e.target.value); d.querySelectorAll('#gList .li').forEach((el) => { el.style.display = el.dataset.n.includes(q) ? '' : 'none'; }); }); });
}
function gpSave() {
  const S = APP.S;
  const d = +$('#gUeb').value;
  const sel = [...document.querySelectorAll('#gList input:checked')].map((x) => x.value);
  if (!sel.length) { alert('Bitte mindestens einen Kameraden auswählen.'); return; }
  if (S.gutpunkte.length + sel.length > 200) { alert('Maximal 200 Gutpunkte.'); return; }
  for (const k of sel) S.gutpunkte.push({ datum: d, kamerad: k, bem: '' });
  closeDlg(); changed(); toast(sel.length + ' Gutpunkt(e) eingetragen');
}

/* ---------- Auswertung ---------- */
function viewAusw() {
  const C = APP.C;
  const tabs = [['ja', 'Jahresauswertung'], ['zw', `Zu wenig Übungen (${C.zuWenig.length})`], ['ks', 'Kameraden-Statistik'], ['gr', 'Je Gruppe']];
  let body = '';
  if (APP.ausw === 'ja') body = `<div class="card"><h2>Jahresauswertung</h2>${jaTable()}<p class="mut small">Beteiligung bisher = Durchschnitt aller übungspflichtigen Kameraden (je Kamerad max. 100 %), gerechnet auf die Pflichtübungen bis heute. Eine vergangene Übung ohne Eintrag gilt als nicht abgehalten.</p></div>`;
  if (APP.ausw === 'zw') {
    const pfl = C.jaRows.map((r) => `${r.label} ${r.C === 0 ? 'kein Termin' : r.D + ' von ' + r.C}`).join(' · ');
    body = `<div class="card"><h2>Zu wenig Übungen</h2><p class="mut small" style="margin-top:0">Mindestbeteiligung: <b>${pct(APP.S.settings.mindest)}</b> · Pflichtübungen bis heute: ${esc(pfl)}<br>Rot = gesamt unter der Mindestbeteiligung · Gelb = gesamt erreicht, aber ein Teil darunter (▼)</p>
      ${C.zuWenig.length ? `<div class="tw"><table class="t"><thead><tr><th>Nr.</th><th>Name</th><th>Zug</th><th class="n">Soll bis heute</th><th class="n">Angerechnet</th><th class="n">Beteil.</th><th class="n">Entsch.</th><th>Beteiligung je Teil</th><th>Bemerkung</th></tr></thead><tbody>
      ${C.zuWenig.map((k) => `<tr class="${k.color === 2 ? 'red' : k.color === 1 ? 'yel' : ''}"><td>${k.Q}</td><td><b>${esc(k.m.nach)}</b> ${esc(k.m.vor)}</td><td>${esc(k.m.zug || 'Kommando')}</td><td class="n">${k.R}</td><td class="n">${k.V}</td><td class="n">${pct(k.T)}</td><td class="n">${k.S}</td><td>${esc(k.U)}</td><td>${esc(k.m.bem)}</td></tr>`).join('')}</tbody></table></div>` : '<div class="note ok">Alle erreichen die Mindestbeteiligung. 👍</div>'}</div>`;
  }
  if (APP.ausw === 'ks') {
    body = `<div class="card"><h2>Kameraden-Statistik</h2><div class="tw"><table class="t"><thead><tr><th>Name</th><th>Zug</th><th class="n">Zug Soll</th><th class="n">Zug besucht</th><th class="n">Zug Bet.</th><th class="n">Entsch.</th><th class="n">ATS</th><th class="n">MA</th><th class="n">EG</th><th class="n">CH</th><th class="n">Gesamt</th><th class="n">Stunden</th></tr></thead><tbody>
      ${C.kam.map((k) => `<tr><td style="${k.res ? 'color:var(--success-ink)' : ''}${k.Q !== '' ? ';color:var(--brand-ink);font-weight:700' : ''}">${esc(k.m.nach)} ${esc(k.m.vor)}</td><td>${esc(k.m.zug)}</td><td class="n">${k.F}</td><td class="n">${k.G}</td><td class="n">${isNum(k.H) ? pct(k.H) : esc(k.H)}</td><td class="n">${k.I}</td><td class="n">${k.J}</td><td class="n">${k.K}</td><td class="n">${k.L}</td><td class="n">${k.M}</td><td class="n"><b>${k.N}</b></td><td class="n">${xround(k.O, 1)}</td></tr>`).join('')}</tbody></table></div>
      <p class="mut small">Rot = steht auf der Liste „Zu wenig Übungen“ · Grün = Reserve / 65+</p></div>`;
  }
  if (APP.ausw === 'gr') body = `<div class="card"><h2>Beteiligung je Gruppe</h2>${gruppenTable()}</div>`;
  return `<div class="seg" style="margin-bottom:12px;overflow-x:auto">${tabs.map(([k, l]) => `<button data-a="ausw" data-k="${k}" class="${APP.ausw === k ? 'on' : ''}">${esc(l)}</button>`).join('')}</div>${body}`;
}
function gruppenRows() {
  const C = APP.C, out = [];
  for (const [zk, zi] of [['Z1', 0], ['Z2', 1]]) {
    const L = C.sheets[zk];
    for (const g of [1, 2, 3]) {
      const idx = L.rows.map((m, i) => (str(m.gruppe) === String(g) ? i : -1)).filter((i) => i >= 0);
      if (!idx.length) continue;
      const B = idx.filter((i) => isNum(L.stats[i].E)).length;
      const Cc = zi === 0 ? C.D.Z1 : C.D.Z2;
      const D = xround(idx.reduce((a, i) => a + N(L.stats[i].H), 0) * Cc);
      out.push({ label: `${APP.S.listen.zuege[zi]} – Gruppe ${g}`, B, C: Cc, D, E: B * Cc === 0 ? '–' : Math.min(1, D / (B * Cc)) });
    }
  }
  return out;
}
function gruppenTable() {
  const r = gruppenRows();
  return `<div class="tw"><table class="t"><thead><tr><th>Gruppe</th><th class="n">Kameraden</th><th class="n">Übungen bis heute</th><th class="n">Besuche</th><th class="n">Beteiligung</th></tr></thead><tbody>${r.map((x) => `<tr><td>${esc(x.label)}</td><td class="n">${x.B}</td><td class="n">${x.C}</td><td class="n">${x.D}</td><td class="n">${pct(x.E)}</td></tr>`).join('')}</tbody></table></div>`;
}

/* ---------- Drucken ---------- */
function viewDruck() {
  const b = (a, l, d) => `<div class="printbtn"><button class="btn pri" data-a="print" data-p="${a}">📄 ${l}</button><div class="mut small">${d}</div></div>`;
  return `<div class="card"><h2>Drucken / als PDF speichern</h2>
  <p class="mut small" style="margin-top:0">Es öffnet sich der Druckdialog des Browsers. Dort als Drucker <b>„Als PDF speichern“</b> wählen (am Handy: Teilen → Drucken → PDF). Papier A4, Ränder „Standard“, Hintergrundgrafiken einschalten.</p>
  ${b('ausw', 'Auswertungen als PDF', 'PDF mit Auswertung, Atemschutzträger, Maschinisten, Einsatzgruppe, Chargen, 1. Zug, 2. Zug, Jahresauswertung, Kameraden-Statistik und Zu wenig Übungen')}
  ${b('verl', 'Verleseliste als PDF', 'PDF der Verleseliste: je Bereich (1. Zug, 2. Zug, Maschinisten, Einsatzgruppe, Chargen, Atemschutz) eine Seite mit allen Übungsterminen zum Abhaken')}
  ${b('plan', 'Jahresplan als PDF', 'PDF im Feuerwehr-Design – Jahresplan auf einer Seite, dazu die Gruppeneinteilung')}
  ${b('eins', 'Einsatzbericht als PDF', 'PDF des leeren Einsatzbericht-Formulars (2 Seiten): Vorderseite zum Ausfüllen, Rückseite mit der aktuellen Mannschaftsliste zum Ankreuzen – beidseitig drucken')}
  ${b('anw', 'Anwesenheitslisten als PDF', 'Alle sechs Anwesenheitsreiter mit Kreuzerl, Soll, Teilnahmen und Beteiligung')}
  </div>`;
}

/* ---------- Einstellungen ---------- */
function viewEinst() {
  const S = APP.S, C = APP.C, st = S.settings;
  const inp = (id, v, ph = '') => `<input id="${id}" data-a="set" value="${esc(v)}" placeholder="${esc(ph)}">`;
  const ro = APP.readOnly, mode = LSX.get('ub.mode') || 'auto';
  return `<div class="card accent"><h2>Dieses Gerät</h2>
    <div class="f"><label>Modus</label><select data-a="mode">
      <option value="auto" ${mode === 'auto' ? 'selected' : ''}>Automatisch (jetzt: ${CAN_WRITE ? 'Bearbeiten' : 'Ansehen &amp; Drucken'})</option>
      <option value="view" ${mode === 'view' ? 'selected' : ''}>Ansehen &amp; Drucken – eintragen in der Excel-App (iPhone)</option>
      <option value="edit" ${mode === 'edit' ? 'selected' : ''}>Bearbeiten und direkt in die Datei speichern (PC)</option></select></div>
    <div class="f"><label>Link zur Excel-Datei (für „In Excel eintragen“)</label><input data-a="xlink" value="${esc(LSX.get('ub.excelLink'))}" placeholder="https://d.docs.live.net/…/Jahresplan_2027.xlsm" autocomplete="off"></div>
    <p class="mut small" style="margin-top:-4px">Am PC in Excel: <b>Datei › Informationen › Pfad kopieren</b> und hier einfügen. Leer lassen = der Knopf öffnet nur die Excel-App (dort die Datei unter „Angeheftet“ wählen).</p>
    <div class="row">${excelBtn('Excel-Link testen', 'btn')}</div></div>
  <fieldset class="form" ${ro ? 'disabled' : ''}>
  <div class="card"><h2>Einstellungen</h2>${ro ? '<p class="mut small" style="margin-top:0">Nur am PC änderbar.</p>' : ''}
    <div class="f2"><div class="f"><label>Stunden je Übung</label>${inp('sStd', st.stunden)}</div><div class="f"><label>Mindestbeteiligung in %</label>${inp('sMin', isNum(st.mindest) ? xround(st.mindest * 100, 2) : '')}</div></div>
    <div class="f"><label>Jahr auf den Druckblättern (leer = automatisch → ${C.jahr})</label>${inp('sJahr', st.jahr, 'automatisch')}</div>
    <div class="f"><label>Hinweistext unten im Jahresplan</label><textarea id="sHin" data-a="set">${esc(st.hinweis)}</textarea></div></div>
  <div class="card"><h2>Kommando & Beauftragte</h2><p class="mut small" style="margin-top:0">Für Jahresplan, Gruppeneinteilung und Einsatzbericht.</p>
    <div class="tw"><table class="t"><thead><tr><th>Funktion</th><th>Dienstgrad</th><th>Nachname</th><th>Vorname</th></tr></thead><tbody>
    ${[...S.kommando.beauftragte, ...S.kommando.unterschriften].map((k) => `<tr>${['f', 'dg', 'nach', 'vor'].map((f) => `<td style="padding:3px"><input data-a="kom" data-r="${k.r}" data-f="${f}" value="${esc(k[f])}" style="width:100%;border:1px solid var(--border);border-radius:6px;padding:6px;min-width:${f === 'f' ? 180 : 70}px"></td>`).join('')}</tr>`).join('')}
    </tbody></table></div>
    <h3>Fahrzeuge (Einsatzbericht Rückseite)</h3>
    <div class="row">${S.kommando.fahrzeuge.map((f) => `<input data-a="fzg" data-r="${f.r}" value="${esc(f.name)}" style="width:120px;border:1px solid var(--border);border-radius:8px;padding:8px">`).join('')}</div></div>
  </fieldset>
  <div class="card"><h2>Datencheck</h2>${C.check.map((c) => `<div class="row small" style="padding:6px 0;border-bottom:1px solid var(--border)"><span style="width:20px">${c.ok ? '✅' : '⚠️'}</span><b class="grow">${esc(c.label)}</b><span class="mut">${esc(c.msg)}</span></div>`).join('')}</div>
  <div class="card"><h2>Datei</h2><p class="small mut" style="margin-top:0">Geöffnet: <b>${esc(APP.fileName)}</b> · Stand ${esc(fmtStamp(APP.lastModified))}${APP.handle ? ' · direktes Speichern möglich' : ''}${APP.hasVba ? ' · Makros vorhanden ✓' : ' · <b style="color:var(--danger-ink)">Makros fehlen!</b>'}</p>
    <div class="row"><button class="btn" data-a="open">${ro ? 'Neu öffnen' : 'Andere Datei öffnen'}</button>${ro ? '' : '<button class="btn" data-a="save-download">Kopie herunterladen</button><button class="btn pri" data-a="ny-form">Neues Jahr anlegen</button>'}<button class="btn danger" data-a="close-file">Datei schließen</button></div>
    <p class="mut small">${ro ? 'Am iPhone wird in der Excel-App eingetragen. Mitglieder, Übungen und das neue Jahr bitte am PC bearbeiten.' : 'Wurde die Datei inzwischen in Excel (z. B. am iPhone) geändert, führt die App beim Speichern beide Stände zusammen und fragt vorher nach.'}</p></div>`;
}
function mehrSheet() {
  const C = APP.C;
  const it = [['gut', 'Gutpunkte', 'Gäste bei Bereichsübungen'], ['ausw', 'Auswertung', 'Jahresauswertung, Zu wenig Übungen, Statistik'], ['druck', 'Drucken / PDF', 'Jahresplan, Verleseliste, Einsatzbericht, Auswertungen'], ['einst', 'Einstellungen', 'Stunden, Mindestbeteiligung, Kommando, Neues Jahr']];
  dialog('Mehr', `<div class="list">${it.map(([k, l, d]) => `<div class="li" data-a="go" data-v="${k}"><span class="ic">${IC[k]}</span><div class="main"><div class="t">${l}${k === 'ausw' && C.zuWenig.length ? ` <span class="badge">${C.zuWenig.length}</span>` : ''}</div><div class="s">${d}</div></div><span class="chev">${IC.chev}</span></div>`).join('')}</div>`,
    '<button class="btn block" data-a="dlg-close">Schließen</button>');
}

/* ---------- Neues Jahr ---------- */
function nyBaseYear() {
  const cnt = {};
  for (const u of APP.C.ex) { const y = serialToDate(u.datum).getUTCFullYear(); cnt[y] = (cnt[y] || 0) + 1; }
  const ys = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a]);
  return ys.length ? +ys[0] : APP.C.jahr;
}
function newYearForm() {
  const C = APP.C, S = APP.S;
  if (APP.dirty) { alert('Bitte zuerst die aktuellen Änderungen speichern – dann das neue Jahr anlegen.'); return; }
  const base = nyBaseYear(), y = base + 1;
  const name = /\d{4}/.test(APP.fileName) ? APP.fileName.replace(/\d{4}/, y) : `Jahresplan_${y}.xlsm`;
  const aus = S.members.filter((m) => /ausgetreten/i.test(m.bem)).length;
  const rad = (v, l, d, on) => `<label class="li" style="cursor:pointer"><input type="radio" name="nyT" value="${v}" ${on ? 'checked' : ''} style="width:20px;height:20px;accent-color:var(--brand-ink)"><div class="main"><div class="t">${l}</div><div class="s" style="white-space:normal">${d}</div></div></label>`;
  dialog('Neues Jahr anlegen', `
    <p class="mut small" style="margin-top:0">Aus <b>${esc(APP.fileName)}</b> wird eine <b>neue Datei</b> gemacht. Die bisherige Datei bleibt unverändert (Auswertung vom Vorjahr bleibt erhalten).</p>
    <div class="f2"><div class="f"><label>Neues Jahr</label><input id="nyJahr" type="number" value="${y}"></div><div class="f"><label>Dateiname</label><input id="nyName" value="${esc(name)}"></div></div>
    <div class="f" style="margin-bottom:4px"><label>Übungstermine (bisher ${base})</label></div><div class="list" style="margin-bottom:12px">
      ${rad('woche', 'Ins neue Jahr übernehmen – gleicher Wochentag', 'z. B. Samstag bleibt Samstag (52 Wochen später). Danach nur noch einzelne Termine anpassen.', true)}
      ${rad('datum', 'Ins neue Jahr übernehmen – gleiches Datum', 'z. B. 21.03. bleibt 21.03. (Wochentag ändert sich).', false)}
      ${rad('leer', 'Alle Termine löschen', 'Der Jahresplan wird komplett neu eingetragen.', false)}
    </div>
    ${aus ? `<div class="tg"><label><input type="checkbox" id="nyAus"> ${aus} Ausgetretene entfernen (Bemerkung enthält „ausgetreten“)</label></div>` : ''}
    <div class="note small">Gelöscht werden: alle Kreuzerl (x/e/g) und alle Gutpunkte.<br>Übernommen werden: Mitglieder, Kommando, Fahrzeuge, Einstellungen.</div>`,
    `<span class="grow"></span><button class="btn" data-a="dlg-close">Abbrechen</button><button class="btn pri" data-a="ny-create">Neue Datei erstellen</button>`);
}
async function newYearCreate() {
  const S0 = APP.S, C = APP.C;
  const y = parseInt($('#nyJahr').value, 10);
  if (!(y > 2000 && y < 2200)) { alert('Bitte ein gültiges Jahr eingeben.'); return; }
  let name = $('#nyName').value.trim() || `Jahresplan_${y}.xlsm`;
  if (!/\.xlsm$/i.test(name)) name += '.xlsm';
  if (name === APP.fileName) { alert('Bitte einen anderen Dateinamen wählen – die alte Datei soll erhalten bleiben.'); return; }
  const mode = (document.querySelector('input[name="nyT"]:checked') || {}).value || 'woche';
  const ausw = $('#nyAus') && $('#nyAus').checked;
  const S = JSON.parse(JSON.stringify(S0));
  const delta = y - nyBaseYear();
  const shift = (d) => {
    if (!isNum(d)) return d;
    if (mode === 'woche') return d + Math.round(delta * 365.2425 / 7) * 7;
    const o = serialToDate(d);
    return Math.round((Date.UTC(o.getUTCFullYear() + delta, o.getUTCMonth(), o.getUTCDate()) - EPOCH) / 86400000);
  };
  S.kreuzerl = {}; S.gutpunkte = []; S.warnings = [];
  S.uebungen = mode === 'leer' ? [] : S.uebungen.map((u) => ({ ...u, datum: shift(u.datum) }));
  if (ausw) S.members = S.members.filter((m) => !/ausgetreten/i.test(m.bem));
  if (isNum(S.settings.jahr) || mode === 'leer') S.settings.jahr = y;
  let blob;
  try { const wb = await Workbook.open(APP.bytes); await writeModel(wb, S, { clearGrid: true }); blob = await wb.build(); }
  catch (e) { console.error(e); alert('Die neue Datei konnte nicht erstellt werden:\n' + e.message); return; }
  closeDlg();
  const bytes = await blob.arrayBuffer();
  const file = new File([blob], name, { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
  // PC: Speicherort wählen (z. B. OneDrive-Ordner) – dann kann direkt weitergearbeitet und gespeichert werden
  if (window.showSaveFilePicker) {
    try {
      const h = await window.showSaveFilePicker({ suggestedName: name, types: [{ description: 'Excel mit Makros', accept: { 'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'] } }] });
      const w = await h.createWritable(); await w.write(blob); await w.close();
      const f = await h.getFile();
      await loadBytes(bytes, f.name, h, f.lastModified);
      toast(`Neues Jahr ${y} angelegt: ${f.name} ✓`, 5000); return;
    } catch (e) { if (e && e.name === 'AbortError') return; console.warn(e); }
  }
  let shared = false;
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file] }); shared = true; } catch (e) { if (e.name === 'AbortError') return; }
  }
  if (!shared) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }
  await loadBytes(bytes, name, null, Date.now());
  toast(`Neues Jahr ${y} angelegt: ${name} – bitte in OneDrive / Google Drive ablegen (als neue Datei, die alte bleibt).`, 7000);
}

/* ---------- Ereignisse ---------- */
document.addEventListener('click', async (e) => {
  const el = e.target.closest('[data-a]'); if (!el) return;
  const a = el.dataset.a, i = el.dataset.i;
  const MUT = ['mark', 'cycle', 'ueb-new', 'ueb-save', 'ueb-del', 'mit-new', 'mit-save', 'mit-del', 'mit-sort', 'gp-add', 'gp-save', 'gp-del', 'save', 'save-direct', 'save-share', 'save-merge', 'save-download', 'save-merged', 'ny-form', 'ny-create'];
  if (MUT.includes(a) && roGuard()) return;
  if (MUT.includes(a) && APP.busy) { toast('Speichert gerade … bitte kurz warten'); return; }
  switch (a) {
    case 'open': closeDlg(); openFile(); break;
    case 'go': closeDlg(); APP.view = el.dataset.v; render(); window.scrollTo(0, 0); break;
    case 'mehr': mehrSheet(); break;
    case 'save': saveMenu(); break;
    case 'save-direct': closeDlg(); saveFile('direct'); break;
    case 'save-share': closeDlg(); saveFile('share'); break;
    case 'save-merge': $('#mergeIn').click(); break;
    case 'save-download': closeDlg(); saveFile('download'); break;
    case 'save-merged': closeDlg(); if (APP.pendingMerge) {
      const pm = APP.pendingMerge; APP.pendingMerge = null;
      if (!sameData(pm.snap, APP.S)) { toast('In der App wurde inzwischen etwas geändert – es wird neu abgeglichen …', 4000); saveFile('direct'); break; }
      APP.busy = true; try { await writeChecked(pm.r.blob, pm.fresh, 'Zusammengeführt und gespeichert ✓', pm.r.S, pm.snap); } finally { APP.busy = false; }
    } break;
    case 'ro-discard': if (confirm('Liste der nicht übertragenen Eintragungen verwerfen? (Erst, wenn du sie in der Excel-App nachgetragen hast.)')) { APP.pend = null; await IDB.del('pending'); render(); } break;
    case 'dlg-close': closeDlg(); break;
    case 'att-open': APP.sel = +i; APP.view = 'anw'; APP.attMode = 'liste'; render(); window.scrollTo(0, 0); break;
    case 'att-sel': APP.sel = +i; render(); break;
    case 'attmode': APP.attMode = el.dataset.m; render(); break;
    case 'mark': { const cur = APP.S.kreuzerl[el.dataset.k] || ''; setMark(el.dataset.k, cur === el.dataset.v ? '' : el.dataset.v); break; }
    case 'cycle': { const cur = APP.S.kreuzerl[el.dataset.k] || ''; const nx = { '': 'x', x: 'e', e: 'g', g: '' }[cur] ?? ''; setMark(el.dataset.k, nx); break; }
    case 'ueb-new': uebForm(null); break;
    case 'ueb-edit': uebForm(+i); break;
    case 'ueb-save': uebSave(i); break;
    case 'ueb-del': uebDel(+i); break;
    case 'mit-new': mitForm(null); break;
    case 'mit-edit': mitForm(+i); break;
    case 'mit-save': mitSave(i); break;
    case 'mit-del': mitDel(+i); break;
    case 'mit-sort': if (confirm('Mitglieder nach Zug und Gruppe sortieren? (Zugskommandant, je Gruppe Gruppenkommandant, Stellvertreter, dann alphabetisch)')) { sortMembers(APP.S); changed(); toast('Sortiert'); } break;
    case 'gp-add': gpForm(el.dataset.d); break;
    case 'gp-save': gpSave(); break;
    case 'gp-del': if (confirm('Gutpunkt entfernen?')) { APP.S.gutpunkte.splice(+i, 1); changed(); } break;
    case 'ausw': APP.ausw = el.dataset.k; render(); break;
    case 'print': doPrint(el.dataset.p); break;
    case 'close-file': if (!APP.dirty || confirm('Es gibt nicht gespeicherte Änderungen. Trotzdem schließen?')) { APP.S = null; APP.bytes = null; APP.dirty = false; await IDB.del('session'); await IDB.del('handle'); render(); } break;
    case 'restore': await restoreSession(); break;
    case 'ny-form': newYearForm(); break;
    case 'ny-create': newYearCreate(); break;
  }
});
document.addEventListener('change', (e) => {
  const el = e.target;
  const a = el.dataset.a;
  if (a === 'attsheet') { APP.attSheet = el.value; render(); }
  if (a === 'mode') { LSX.set('ub.mode', el.value === 'auto' ? '' : el.value); applyMode(); render(); toast(APP.readOnly ? 'Dieses Gerät: Ansehen & Drucken' : 'Dieses Gerät: Bearbeiten'); return; }
  if (a === 'xlink') { LSX.set('ub.excelLink', el.value.trim()); render(); toast('Excel-Link gespeichert'); return; }
  if (['set', 'kom', 'fzg'].includes(a) && APP.readOnly) { render(); roInfo(); return; }
  if (['set', 'kom', 'fzg'].includes(a) && APP.busy) { render(); toast('Speichert gerade … bitte kurz warten'); return; }
  if (a === 'gp-ueb') gpForm(el.value);
  if (a === 'set') {
    const S = APP.S, v = el.value.trim();
    const num = (x) => { const n = Number(String(x).replace(',', '.')); return x === '' ? '' : isNaN(n) ? x : n; };
    if (el.id === 'sStd') S.settings.stunden = num(v);
    if (el.id === 'sMin') S.settings.mindest = v === '' ? '' : num(v) / 100;
    if (el.id === 'sJahr') S.settings.jahr = num(v);
    if (el.id === 'sHin') S.settings.hinweis = el.value;
    changed();
  }
  if (a === 'kom') { const k = [...APP.S.kommando.beauftragte, ...APP.S.kommando.unterschriften].find((x) => x.r === +el.dataset.r); k[el.dataset.f] = el.value.trim(); changed(); }
  if (a === 'fzg') { const f = APP.S.kommando.fahrzeuge.find((x) => x.r === +el.dataset.r); f.name = el.value.trim(); changed(); }
});
document.addEventListener('input', (e) => {
  if (e.target.dataset.a === 'mit-q') {
    APP.memberQ = e.target.value; const pos = e.target.selectionStart; render();
    const s = $('[data-a="mit-q"]'); s.focus(); s.setSelectionRange(pos, pos);
  }
});
window.addEventListener('beforeunload', (e) => { if (APP.dirty && !APP.readOnly) { e.preventDefault(); e.returnValue = ''; } });

async function restoreSession() {
  const s = await IDB.get('session');
  if (!s) return;
  APP.S = s.S; assignIds(APP.S); APP.base = s.base || clone(s.S); APP.pending = null; APP.bytes = s.bytes; APP.fileName = s.fileName; APP.dirty = s.dirty; APP.lastModified = s.lastModified || 0; APP.hasVba = s.hasVba !== false;
  APP.handle = s.handle && s.handle.name === s.fileName ? s.handle : null;
  if (APP.readOnly && APP.dirty) { await stashPending(APP.base, APP.S, APP.fileName); APP.S = clone(APP.base); APP.dirty = false; persist(); }
  try { await extractLogos(await Workbook.open(APP.bytes)); } catch { /* egal */ }
  recalc(); render();
  toast('Letzter Stand wiederhergestellt' + (APP.dirty ? (APP.readOnly ? ' – mit nicht übertragenen Eintragungen' : ' – noch nicht gespeichert!') : '') + ` (Stand ${fmtStamp(APP.lastModified)})`, 4000);
}

async function init() {
  $('#fileIn').addEventListener('change', (e) => onFileInput(e.target.files[0]));
  $('#mergeIn').addEventListener('change', (e) => onMergeInput(e.target.files[0]));
  applyMode();
  render();
  IDB.del('handle');
  if (APP.readOnly) {
    const s0 = await IDB.get('session');
    if (s0 && s0.dirty && s0.S && s0.base) { await stashPending(s0.base, s0.S, s0.fileName); s0.S = s0.base; s0.dirty = false; await IDB.set('session', s0); }
    APP.pend = (await IDB.get('pending')) || null;
  }
  const s = await IDB.get('session');
  if (s && s.S) {
    const when = new Date(s.savedAt).toLocaleString('de-AT');
    const box = $('#restore');
    if (box) box.innerHTML = APP.readOnly
      ? `<div class="card" style="text-align:left"><b>Zuletzt geöffnet</b><div class="mut small">${esc(s.fileName)} · Stand ${esc(fmtStamp(s.lastModified))}</div>${APP.pend ? '<div class="small" style="color:var(--warning-ink);font-weight:600">Es gibt noch nicht übertragene Eintragungen – die Liste erscheint nach dem Öffnen auf der Übersicht.</div>' : ''}<div class="mut small">Für den aktuellen Stand die Datei oben neu aus OneDrive öffnen.</div><button class="btn" data-a="restore" style="margin-top:8px">Alten Stand ansehen</button></div>`
      : `<div class="card" style="text-align:left"><b>Weiterarbeiten?</b><div class="mut small">${esc(s.fileName)} · zuletzt ${when}${s.dirty ? ' · <b style="color:var(--brand-ink)">nicht gespeicherte Änderungen</b>' : ''}</div><button class="btn pri" data-a="restore" style="margin-top:8px">Letzten Stand öffnen</button></div>`;
  }
  const drop = $('#drop');
  document.addEventListener('dragover', (e) => { e.preventDefault(); const d = $('#drop'); if (d) d.classList.add('over'); });
  document.addEventListener('dragleave', () => { const d = $('#drop'); if (d) d.classList.remove('over'); });
  document.addEventListener('drop', (e) => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) onFileInput(f); });
  if ('launchQueue' in window) window.launchQueue.setConsumer(async (p) => { if (p.files && p.files[0]) { const h = p.files[0]; const f = await h.getFile(); await openBytes(await f.arrayBuffer(), f.name, h, f.lastModified); } });
  void drop;
}
document.addEventListener('DOMContentLoaded', init);
