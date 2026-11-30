'use strict';
/* =====================================================================
   Druckansichten (Browser-Druck → „Als PDF speichern“)
   ===================================================================== */
function pHead(kicker, title, year) {
  const L = APP.logos;
  return `<div class="ph"><div class="pl">${L.left ? `<img src="${L.left}">` : '🚒'}</div>
    <div class="pt"><div class="pk">${esc(kicker)}</div><div class="pn">${esc(title)} ${year ? `<span>${esc(year)}</span>` : ''}</div></div>
    <div class="ps"></div><div class="pr">${L.right ? `<img src="${L.right}">` : ''}</div></div>`;
}
const ffName = () => 'FREIWILLIGE FEUERWEHR ' + (orgName() || '').toUpperCase();
function orgName() {
  const k = APP.S.kommando.beauftragte[0];
  const m = /Feuerwehr\s+(.+)$/i.exec(k ? k.f : '');
  return m ? m[1].trim() : '';
}
const sig = (r) => { const k = APP.S.kommando.unterschriften.find((x) => x.r === r); return k ? [k.dg, (k.nach || '').toUpperCase(), k.vor].filter(Boolean).join(' ') : ''; };
const fmtP = (x) => (isNum(x) ? xround(x * 100) + '%' : x === '–' ? '–' : '');

function doPrint(kind) {
  const C = APP.C, S = APP.S, J = C.jahr;
  let html = '', title = '';
  if (kind === 'plan') { html = pagePlan() + pageGruppen(); title = 'Jahresplan ' + J; }
  if (kind === 'verl') { html = pagesVerl(); title = 'Verleseliste ' + J; }
  if (kind === 'eins') { html = pageEinsatz() + pageRueck(); title = 'Einsatzbericht Vorlage'; }
  if (kind === 'anw') { html = SHEETS.map((d) => pagesGrid(d.key)).join(''); title = 'Anwesenheitslisten ' + J; }
  if (kind === 'ausw') {
    html = pageAuswertung() + ['AS', 'MA', 'EG', 'CH', 'Z1', 'Z2'].map((k) => pagesGrid(k)).join('') + pageJA() + pageKS() + pageZW();
    title = 'Auswertung ' + J;
  }
  const root = $('#printRoot');
  root.innerHTML = html;
  const old = document.title; document.title = title;
  document.body.classList.add('printing');
  const imgs = [...root.querySelectorAll('img')];
  Promise.all(imgs.map((i) => (i.complete ? 1 : new Promise((r) => { i.onload = i.onerror = r; })))).then(() => {
    if (window.__noPrint) return;
    setTimeout(() => {
      window.print();
      setTimeout(() => { document.body.classList.remove('printing'); document.title = old; root.innerHTML = ''; }, 500);
    }, 50);
  });
}

/* ---------- Jahresplan ---------- */
function pagePlan() {
  const S = APP.S, C = APP.C, L = S.listen;
  const ex = S.uebungen.map((u, i) => ({ ...u, row: i })).filter((u) => isNum(u.datum) && u.art !== '');
  const key = (u) => { const t = C.artIdx(u.art); const r = t >= 0 && isNum(L.reihe[t]) ? L.reihe[t] : 99; return r * 100000 + u.datum + u.row / 100000; };
  ex.sort((a, b) => key(a) - key(b));
  const groups = [];
  for (const u of ex) { const g = groups[groups.length - 1]; if (g && eq(g.art, u.art)) g.items.push(u); else groups.push({ art: u.art, items: [u] }); }
  const colors = ['#2c4a7a', '#7a3fa0', '#2d8a4e', '#2c4a7a', '#e04848', '#e04848', '#f07c1b', '#2c4a7a', '#e8b400', '#2d8a4e', '#8a94a6'];
  const n = ex.length;
  const rowH = Math.max(5.2, Math.min(9.5, (200 - groups.length * 4) / Math.max(1, n)));
  const body = groups.map((g) => {
    const t = C.artIdx(g.art);
    const label = t >= 0 && L.bez[t] ? L.bez[t] : g.art.toUpperCase();
    return `<tbody class="jg"><tr class="sp"><td colspan="6"></td></tr>${g.items.map((u, i) => `<tr style="height:${rowH}mm">
      ${i === 0 ? `<td class="bz" rowspan="${g.items.length}" style="border-left:3mm solid ${colors[t] || '#8a94a6'}">${esc(label)}</td>` : ''}
      <td class="b">${fmtDate(u.datum)}</td><td class="m">${weekday(u.datum)}</td><td class="b c">${esc(fmtTime(u.zeit))}</td><td>${esc(u.thema)}</td><td>${esc(u.gest)}</td></tr>`).join('')}</tbody>`;
  }).join('');
  return `<section class="pg">${pHead(ffName() + ' · GEMEINDE ALBECK', 'JAHRESPLAN', C.jahr)}
    <table class="jp"><thead><tr><th style="width:24%">Bereich</th><th style="width:13%">Datum</th><th style="width:11%">Tag</th><th style="width:8%" class="c">Zeit</th><th style="width:22%">Anmerkung</th><th>Übungsgestaltung</th></tr></thead>${body}</table>
    <div class="grow1"></div>
    <div class="hint">${esc(S.settings.hinweis)}</div>
    <div class="sigs"><div><div class="sl"></div><div class="sk">Übungsleiter</div><b>${esc(sig(26))}</b></div><div style="text-align:right"><div class="sl"></div><div class="sk">Kommandant</div><b>${esc(sig(27))}</b></div></div>
  </section>`;
}

/* ---------- Gruppeneinteilung ---------- */
function kommandoTable() {
  const b = APP.S.kommando.beauftragte;
  const half = 8;
  const cell = (k) => (k && k.f ? `<td class="kf">${esc(k.f)}</td><td class="kd">${esc(k.dg)}</td><td class="b">${esc(k.nach)}</td><td>${esc(k.vor)}</td>` : '<td colspan="4"></td>');
  let rows = '';
  for (let i = 0; i < half; i++) rows += `<tr>${cell(b[i])}${cell(b[i + half])}</tr>`;
  return `<table class="kt">${rows}</table>`;
}
function zugBlock(z, withBox) {
  const C = APP.C;
  const zk = z.zk[0];
  const zkTxt = zk ? sig(z.zi === 0 ? 24 : 25) || `${zk.nach.toUpperCase()} ${zk.vor}` : sig(z.zi === 0 ? 24 : 25);
  const grs = z.gruppen.filter((g, i) => i < 2 || g.members.length);
  const box = withBox ? '☐ ' : '';
  return `<div class="zb"><div class="zh"><span class="zn">${z.zi + 1}</span><span class="zt">ZUG</span><span class="grow1"></span><span class="zk"><small>ZUGSKOMMANDANT</small>${box}${esc(zkTxt)}</span></div>
    <div class="gr g${grs.length}">${grs.map((g) => {
      const rows = [...g.members];
      while (rows.length < (withBox ? 14 : 15)) rows.push(null);
      return `<div class="gc"><div class="gh">GRUPPE ${g.g}<span>Stärke <b>${g.members.length}</b></span></div>
        <table class="gt"><tr><th>${withBox ? '' : ''}Funktion</th><th>Nachname</th><th>Vorname</th></tr>
        ${rows.map((m) => m ? `<tr class="${/^GK/.test(C.kuerzel(m)) ? 'gk' : ''}"><td class="kz">${box}${esc(C.kuerzel(m))}</td><td class="b">${esc(m.nach.toUpperCase())}</td><td>${esc(m.vor)}</td></tr>` : '<tr><td>&nbsp;</td><td></td><td></td></tr>').join('')}</table></div>`;
    }).join('')}</div>
    ${z.ohne.length ? `<div class="mut small">Ohne Gruppe: ${z.ohne.map((m) => esc(m.x)).join(', ')}</div>` : ''}</div>`;
}
function pageGruppen() {
  const C = APP.C;
  return `<section class="pg">${pHead(ffName() + ' · MANNSCHAFTSLISTE', 'GRUPPENEINTEILUNG', C.jahr)}
    <h4 class="sh">KOMMANDO &amp; BEAUFTRAGTE</h4>${kommandoTable()}
    ${C.zuege.map((z) => zugBlock(z, false)).join('')}
    <div class="grow1"></div>
    <div class="foot">GK = Gruppenkommandant · GK-Stv. = Stellvertreter · ATS = Atemschutz · EG = Einsatzgruppe · MA = Maschinist · Reserve = Reserve / älter als 65</div>
    <div class="sigs"><div><div class="sl"></div><div class="sk">Übungsleiter</div><b>${esc(sig(26))}</b></div><div style="text-align:right"><div class="sl"></div><div class="sk">Kommandant</div><b>${esc(sig(27))}</b></div></div>
  </section>`;
}

/* ---------- Verleseliste ---------- */
function verlPage(def, cols, title, sections, zkLine) {
  const C = APP.C;
  const NC = 12;
  const cc = [...cols]; while (cc.length < NC) cc.push(null);
  const th = cc.map((c) => `<th class="${c && c.other ? 'oth' : ''} ${c && c.sonder ? 'son' : ''}">${c ? fmtShort(c.date) : ''}</th>`).join('');
  const L = C.sheets[def.key];
  const mark = (m, c) => (c ? (APP.S.kreuzerl[`${def.name}|${m.nach}|${m.vor}|${c.date}`] || '').toUpperCase() : '');
  let used = 0; let body = '';
  for (const s of sections) {
    if (s.title) { body += `<tr class="vs"><td colspan="${NC + 1}">${esc(s.title)}</td></tr>`; used++; }
    for (const m of s.members) {
      const res = eq(m.reserve, 'Ja');
      const hl = s.highlight && s.highlight(m);
      body += `<tr class="${hl ? 'hl' : ''}"><td class="vn" style="${res ? 'color:#2d8a4e' : ''}">${esc(m.nach)} ${esc(m.vor)}</td>${cc.map((c) => `<td>${mark(m, c)}</td>`).join('')}</tr>`;
      used++;
    }
    if (s.gap) { body += `<tr class="gap"><td colspan="${NC + 1}"></td></tr>`; used++; }
  }
  for (let i = used; i < 40; i++) body += `<tr><td class="vn">&nbsp;</td>${cc.map(() => '<td></td>').join('')}</tr>`;
  void L;
  return `<section class="pg">${pHead(ffName() + ' · ANWESENHEIT', 'VERLESELISTE', C.jahr)}
    <div class="vh"><b>${esc(title)}</b><span>${zkLine ? esc(zkLine) : ''}</span></div>
    <table class="vl"><thead><tr><th class="vn">NAME</th>${th}</tr></thead><tbody>${body}</tbody></table>
    <div class="foot">X = Teilgenommen · E = Entschuldigt · G = Gutpunkt · Grün = Reserve / älter als 65${def.zug !== undefined ? ' · Rot = Übung des anderen Zuges' : ''}</div></section>`;
}
function pagesVerl() {
  const C = APP.C;
  let out = '';
  const chunks = (arr) => { const r = []; for (let i = 0; i < Math.max(1, arr.length); i += 12) r.push(arr.slice(i, i + 12)); return r; };
  for (const key of ['Z1', 'Z2', 'MA', 'EG', 'CH', 'AS']) {
    const L = C.sheets[key], def = L.def;
    let sections;
    let zkLine = '';
    if (def.zug !== undefined) {
      const z = C.zuege[def.zug];
      zkLine = 'Zugskommandant: ' + (sig(def.zug === 0 ? 24 : 25) || '');
      const isGK = (m) => m.funktion === 'Gruppenkommandant' || m.funktion === 'Gruppenkommandant-Stv.';
      sections = [];
      if (z.zk.length) sections.push({ title: 'ZUGSKOMMANDANT', members: z.zk, gap: true });
      for (const g of z.gruppen) if (g.members.length) sections.push({ title: 'GRUPPE ' + g.g, members: g.members, highlight: isGK, gap: true });
      if (z.ohne.length) sections.push({ title: 'OHNE GRUPPE', members: z.ohne });
    } else sections = [{ members: L.rows }];
    const title = def.key === 'AS' ? 'Atemschutz' : def.name;
    for (const cols of chunks(L.cols)) out += verlPage(def, cols, title, sections, zkLine);
  }
  return out;
}

/* ---------- Anwesenheitsreiter (Auswertung) ---------- */
function pagesGrid(key) {
  const C = APP.C, L = C.sheets[key], def = L.def;
  const MAXC = 24;
  const parts = []; for (let i = 0; i < Math.max(1, L.cols.length); i += MAXC) parts.push(L.cols.slice(i, i + MAXC));
  return parts.map((cols, pi) => {
    const cc = [...cols]; while (cc.length < 12) cc.push(null);
    const th = cc.map((c) => `<th class="${c && c.other ? 'oth' : ''} ${c && c.sonder ? 'son' : ''}">${c ? fmtShort(c.date) : ''}</th>`).join('');
    const tt = cc.map((c) => `<th class="tt">${c ? esc(c.thema || c.art) : ''}</th>`).join('');
    const rows = L.rows.map((m, i) => {
      const s = L.stats[i];
      return `<tr><td class="n">${i + 1}</td><td class="vn" style="${s.res ? 'color:#2d8a4e' : ''}">${esc(m.nach)}</td><td>${esc(m.vor)}</td><td class="n">${s.E}</td><td class="n">${s.F}</td><td class="n">${s.G}</td><td class="n">${fmtP(s.H)}</td>
        ${cc.map((c) => { if (!c) return '<td></td>'; const v = c.marks[i]; return `<td class="mk ${v}">${v.toUpperCase()}</td>`; }).join('')}</tr>`;
    }).join('');
    return `<section class="pg land">${pHead(ffName() + ' · ANWESENHEIT', def.name.toUpperCase(), C.jahr)}
      <div class="vh"><b>Anzahl: ${L.rows.length} · Übungspflichtig: ${L.ja.pflichtige}</b><span>Soll (Jahr): ${L.sollYear} · bis heute: ${L.sollToday}${parts.length > 1 ? ` · Teil ${pi + 1}/${parts.length}` : ''}</span></div>
      <table class="ag"><thead><tr><th colspan="7"></th>${tt}</tr><tr><th>Nr.</th><th>Nachname</th><th>Vorname</th><th>Soll</th><th>Teiln.</th><th>Ent.</th><th>Bet.</th>${th}</tr></thead><tbody>${rows}
      <tr class="sum"><td colspan="7">Teilnehmer je Übung</td>${cc.map((c) => `<td class="n">${c ? c.teilnehmer : ''}</td>`).join('')}</tr></tbody></table>
      <div class="foot">x = da · e = entschuldigt · g = Gutpunkt · leer = nicht da · Grün = Reserve / 65+ · Rote Spaltenköpfe = Übung des anderen Zugs · grün hinterlegt = Sonderübung</div></section>`;
  }).join('');
}

/* ---------- Auswertung / Jahresauswertung / Statistik / Zu wenig ---------- */
function pageAuswertung() {
  const C = APP.C, S = APP.S;
  const cnt = (f) => C.valid.filter(f).length;
  const z = S.listen.zuege;
  const byZ = (zi, f) => C.valid.filter((m) => m.zugIdx === zi && f(m)).length;
  const yes = (k) => (m) => eq(m[k], 'Ja');
  const D = C.jaRows;
  const tot = C.sheets.AS.ja.C + C.sheets.EG.ja.C + C.sheets.MA.ja.C + C.sheets.CH.ja.C;
  const zOnly = (k, t, past) => C.sheets[k].cols.filter((c) => c.held && c.t === t && (!past || c.past)).length;
  const gw = (k, past) => C.sheets[k].cols.filter((c) => c.held && (c.t === T.GES || c.t === T.WIN) && (!past || c.past)).length;
  const uGes = tot + zOnly('Z1', T.Z1) + zOnly('Z2', T.Z2) + Math.max(gw('Z1'), gw('Z2'));
  const uHeute = C.sheets.AS.ja.D + C.sheets.EG.ja.D + C.sheets.MA.ja.D + C.sheets.CH.ja.D + zOnly('Z1', T.Z1, 1) + zOnly('Z2', T.Z2, 1) + Math.max(gw('Z1', 1), gw('Z2', 1));
  const r = (k) => D.find((x) => x.key === k);
  return `<section class="pg">${pHead(ffName() + ' · ÜBERSICHT', 'AUSWERTUNG', C.jahr)}
    <div class="two"><table class="st"><tr><th>Übersicht</th><th class="n">Anzahl</th></tr>
      <tr><td>Mitglieder gesamt</td><td class="n">${C.valid.length}</td></tr><tr><td>davon Reserve / älter als 65</td><td class="n">${cnt(yes('reserve'))}</td></tr>
      <tr><td>Atemschutzträger</td><td class="n">${cnt(yes('ats'))}</td></tr><tr><td>Maschinisten</td><td class="n">${cnt(yes('ma'))}</td></tr>
      <tr><td>Einsatzgruppe</td><td class="n">${cnt(yes('eg'))}</td></tr><tr><td>Chargen</td><td class="n">${cnt(yes('ch'))}</td></tr>
      <tr><td>Aufgewendete Stunden gesamt</td><td class="n">${xround(C.jaTotal.H)}</td></tr><tr><td>Übungsbeteiligung bis heute</td><td class="n">${fmtP(C.jaTotal.F)}</td></tr></table></div>
    <table class="st"><tr><th>Zug</th><th class="n">Mitglieder</th><th class="n">Atemschutz</th><th class="n">Maschinisten</th><th class="n">Einsatzgruppe</th><th class="n">Chargen</th><th class="n">Reserve/65+</th></tr>
      ${[0, 1].map((zi) => `<tr><td>${esc(z[zi])}</td><td class="n">${byZ(zi, () => true)}</td><td class="n">${byZ(zi, yes('ats'))}</td><td class="n">${byZ(zi, yes('ma'))}</td><td class="n">${byZ(zi, yes('eg'))}</td><td class="n">${byZ(zi, yes('ch'))}</td><td class="n">${byZ(zi, yes('reserve'))}</td></tr>`).join('')}
      <tr class="b"><td>Summe</td>${[() => true, yes('ats'), yes('ma'), yes('eg'), yes('ch'), yes('reserve')].map((f) => `<td class="n">${byZ(0, f) + byZ(1, f)}</td>`).join('')}</tr></table>
    <table class="st"><tr><th>Termine je Art</th><th class="n">Anzahl</th><th class="n">davon bis heute</th><th class="n">Beteiligung bisher</th></tr>
      ${[['Atemschutz', 'AS'], ['Maschinisten', 'MA'], ['Einsatzgruppe', 'EG'], ['Chargen', 'CH'], [z[0] + ' (inkl. Gesamt/Winter)', 'Z1'], [z[1] + ' (inkl. Gesamt/Winter)', 'Z2']].map(([l, k]) => `<tr><td>${esc(l)}</td><td class="n">${r(k).C}</td><td class="n">${r(k).D}</td><td class="n">${fmtP(r(k).F)}</td></tr>`).join('')}
      <tr class="b"><td>Übungen gesamt</td><td class="n">${uGes}</td><td class="n">${uHeute}</td><td class="n">${fmtP(C.jaTotal.F)}</td></tr></table>
    <table class="st"><tr><th>Beteiligung je Gruppe</th><th class="n">Kameraden</th><th class="n">Übungen bis heute</th><th class="n">Besuche</th><th class="n">Beteiligung</th></tr>
      ${gruppenRows().map((x) => `<tr><td>${esc(x.label)}</td><td class="n">${x.B}</td><td class="n">${x.C}</td><td class="n">${x.D}</td><td class="n">${fmtP(x.E)}</td></tr>`).join('')}</table>
  </section>`;
}
function pageJA() {
  const C = APP.C;
  const tr = (r, b) => `<tr class="${b ? 'b' : ''}"><td>${esc(r.label)}</td><td class="n">${r.pflichtige ?? ''}</td><td class="n">${r.C}</td><td class="n">${r.D}</td><td class="n">${r.E}</td><td class="n">${fmtP(r.F)}</td><td class="n">${fmtP(r.G)}</td><td class="n">${xround(r.H)}</td></tr>`;
  return `<section class="pg">${pHead(ffName() + ' · ÜBUNGSJAHR', 'JAHRESAUSWERTUNG', C.jahr)}
    <p class="small">Stunden je Übung: <b>${esc(APP.S.settings.stunden)}</b></p>
    <table class="st"><tr><th>Bereich</th><th class="n">Übungspflichtige Kameraden</th><th class="n">Übungen geplant (Jahr)</th><th class="n">Übungen bis heute</th><th class="n">Anwesenheiten</th><th class="n">Beteiligung bisher</th><th class="n">Beteiligung aufs Jahr</th><th class="n">Aufgewendete Stunden</th></tr>
    ${C.jaRows.map((r) => tr(r)).join('')}${tr({ label: 'Gesamt', pflichtige: '', ...C.jaTotal }, true)}</table>
    <div class="foot" style="text-align:left;line-height:1.6">Beteiligung bisher = Durchschnitt der Beteiligung aller übungspflichtigen Kameraden (je Kamerad höchstens 100 %, gerechnet auf die Übungen bis heute).<br>
    Beteiligung aufs Jahr = dasselbe, gerechnet auf alle Pflichtübungen des Jahres.<br>Übungen bis heute = Pflichtübungen mit Datum bis heute. Eine Übung ohne einen einzigen Eintrag (x/e/g) gilt als nicht abgehalten. Gesamt = Durchschnitt der Bereiche.<br>
    Anwesenheiten zählen alle Besuche: auch Übungen des anderen Zugs, Gutpunkte, Sonderübungen und Besuche der Reserve.<br>Stunden = alle Anwesenheiten × Stunden je Übung.</div></section>`;
}
function pageKS() {
  const C = APP.C;
  const rows = C.kam.map((k, i) => `<tr><td class="n">${i + 1}</td><td class="b" style="${k.res ? 'color:#2d8a4e' : ''}">${esc(k.m.nach)}</td><td>${esc(k.m.vor)}</td><td>${esc(k.m.zug)}</td><td class="c">${k.res ? 'Ja' : ''}</td><td class="n">${k.F}</td><td class="n">${k.G}</td><td class="n">${isNum(k.H) ? fmtP(k.H) : esc(k.H)}</td><td class="n">${k.I}</td><td class="n">${k.J}</td><td class="n">${k.K}</td><td class="n">${k.L}</td><td class="n">${k.M}</td><td class="n b" style="${k.Q !== '' ? 'color:#c62828' : ''}">${k.N}</td><td class="n">${xround(k.O, 1)}</td></tr>`).join('');
  return `<section class="pg land">${pHead(ffName() + ' · ÜBUNGEN JE KAMERAD', 'KAMERADEN-STATISTIK', C.jahr)}
    <table class="st ks"><thead><tr><th>Nr.</th><th>Nachname</th><th>Vorname</th><th>Zug</th><th>Reserve / 65+</th><th class="n">Zug: Soll</th><th class="n">Zug: besucht</th><th class="n">Zug: Beteiligung</th><th class="n">Zug: entschuldigt</th><th class="n">Atemschutz besucht</th><th class="n">Maschinisten besucht</th><th class="n">Einsatzgruppe besucht</th><th class="n">Chargen besucht</th><th class="n">Übungen gesamt</th><th class="n">Stunden</th></tr></thead><tbody>${rows}</tbody></table>
    <div class="foot">„Übungen gesamt“ rot = steht auf der Liste „Zu wenig Übungen“ · Grün = Reserve / 65+</div></section>`;
}
function pageZW() {
  const C = APP.C, S = APP.S;
  const pfl = C.jaRows.map((r) => `${r.label} ${r.C === 0 ? 'kein Termin' : r.D + ' von ' + r.C}`).join('   ·   ');
  const rows = C.zuWenig.map((k) => `<tr class="${k.color === 2 ? 'red' : k.color === 1 ? 'yel' : ''}"><td class="n">${k.Q}</td><td class="b">${esc(k.m.nach)}</td><td>${esc(k.m.vor)}</td><td>${esc(k.m.zug || 'Kommando')}</td><td class="n">${k.R}</td><td class="n">${k.V}</td><td class="n">${fmtP(k.T)}</td><td class="n">${k.S}</td><td>${esc(k.U)}</td><td>${esc(k.m.bem)}</td></tr>`).join('');
  return `<section class="pg land">${pHead(ffName() + ' · ÜBUNGSBETEILIGUNG', 'ZU WENIG ÜBUNGEN', C.jahr)}
    <div class="vh"><b>Mindestbeteiligung: ${fmtP(S.settings.mindest)}</b><span>Anzahl: ${C.zuWenig.length}</span></div>
    <div class="foot" style="text-align:left;margin:0 0 2mm">Pflichtübungen bis heute: ${esc(pfl)}<br>Rot = Gesamtbeteiligung unter der Mindestbeteiligung · Gelb = gesamt erreicht, aber mindestens ein Teil darunter (▼) · Zug = Zug-, Gesamtübungen und Winterschulung · ATS = Atemschutz · MA = Maschinisten · EG = Einsatzgruppe · CH = Chargen</div>
    <table class="st"><thead><tr><th>Nr.</th><th>Nachname</th><th>Vorname</th><th>Zug</th><th class="n">Soll bis heute</th><th class="n">Angerechnet</th><th class="n">Beteil. gesamt</th><th class="n">Entschuldigt</th><th>Beteiligung je Teil (besucht ÷ Soll)</th><th>Bemerkung</th></tr></thead><tbody>${rows || '<tr><td colspan="10" class="c">Alle erreichen die Mindestbeteiligung.</td></tr>'}</tbody></table></section>`;
}

/* ---------- Einsatzbericht ---------- */
function pageEinsatz() {
  const bx = (l) => `<div class="cb">☐ ${esc(l)}</div>`;
  const col = (arr) => `<div>${arr.map(bx).join('')}</div>`;
  const line = (l, w) => `<div class="fl" style="flex:${w || 1}"><div class="lk">${esc(l)}</div><div class="ln"></div></div>`;
  const grid = (cols, rows, first) => `<table class="eg"><tr>${cols.map((c) => `<th>${c}</th>`).join('')}</tr>${Array.from({ length: rows }, (_, i) => `<tr><td class="c">${i + 1}</td>${i === 0 && first ? `<td><b>${esc(first)}</b></td>` + cols.slice(2).map(() => '<td></td>').join('') : cols.slice(1).map(() => '<td></td>').join('')}</tr>`).join('')}</table>`;
  return `<section class="pg eb">${pHead(ffName() + ' · GEMEINDE ALBECK', 'EINSATZBERICHT', '')}
    <h4 class="sh">EINSATZDATEN</h4>
    <div class="frow">${line('Datum', 1)}${line('Einsatzort', 2)}${line('Pflichtbereichsfeuerwehr', 2)}<div class="fl" style="flex:1"><div class="lk">Einsatzart</div>${bx('Brandeinsatz')}${bx('Technischer Einsatz')}</div></div>
    <h4 class="sh">WAS · EINSATZGRUND</h4>
    <div class="c3"><div><div class="lk">Brandeinsatz</div>${col(['Brandeinsatz', 'Blinder Alarm', 'Brandsicherheitswachdienst', 'Fehl-/Täuschungsalarm', 'Nachlöscharbeiten', 'Sonstiges', 'Bereitschaft Brand'])}</div>
      <div><div class="lk">Technischer Einsatz</div>${col(['Auslaufen von Mineralöl, Säuren, Laugen', 'Ausströmen von Gasen/Dämpfen', 'Befreien von Tieren aus Notlagen', 'Bergung Kraftfahrzeuge/sonst. Güter', 'Bergung (Befreien) von verletzten/toten Menschen', 'Erd- oder Felsrutsch/Lawinen', 'Freimachen von Verkehrswegen', 'Hochwasser, Überschwemmung', 'Kanalspülung', 'Notstromversorgung'])}</div>
      <div><div class="lk">&nbsp;</div>${col(['Bereitschaft Techn.', 'Pumparbeit', 'Straßenreinigung', 'Sturmschaden/Schneebruch', 'Suchaktion', 'Taucheinsatz', 'Türöffnung, Wohnungseinstieg', 'Verkehrsunfall', 'Wasserversorgung, Wassertransport', 'Wespen/Hornissen/Bienen', 'Sonstiges'])}</div></div>
    <h4 class="sh">WO · EINSATZOBJEKT &amp; LAGE DES BRANDES</h4>
    <div class="c4"><div><div class="lk">Einsatzobjekt</div>${col(['Gewerbebetrieb', 'Kraftfahrzeug', 'Öffentliche Gebäude', 'Wohn-/Geschäftsgebäude'])}</div><div><div class="lk">&nbsp;</div>${col(['Industriebetrieb', 'Landwirtschaftliche Objekte', 'Verkehrswege (Straße, Schiene)', 'Wald, Wiesen, Fluren', 'Sonstiges'])}</div>
      <div><div class="lk">Lage des Brandes</div>${col(['Arbeitsraum', 'Elektr. Anlage', 'Keller', 'Wohnraum'])}</div><div><div class="lk">&nbsp;</div>${col(['Dachbereich', 'Kamin, Feuerung', 'Lagerraum, Scheune, Garage', 'Sonstiges'])}</div></div>
    <h4 class="sh">WER · ALARMIERTE FEUERWEHREN</h4>
    ${grid(['', 'Feuerwehr', 'Alarm', 'Ausfahrt', 'Einsatzende', 'Einsatzdauer in Std.', 'Mannschafts&shy;stärke', 'Gesamtein&shy;satzstunden', 'Gesamte Kilometer'], 5, 'FF ' + orgName())}
    <h4 class="sh">WOMIT · FEUERWEHRFAHRZEUGE &amp; GERÄTE (ANZAHL)</h4>
    ${grid(['', 'KLF', 'LF', 'TLF', 'RLF', 'KRF', 'DLK GB', 'KDO MTF', 'GSF', 'Anhänger', 'Wasser&shy;fahrzeug', 'Sonstige Fahrz. Geräte', 'Ölbinde&shy;mittel kg', 'Sonder&shy;löschmittel kg/l'], 5)}
    <h4 class="sh">FOLGEN DES EINSATZES</h4>
    <div class="c4 fx"><div class="bx"><div class="lk">Gerettet durch Einsatz</div>${['Menschen', 'Tiere', 'Sachwerte €'].map((l) => `<div class="ll">${l}<span></span></div>`).join('')}</div>
      <div class="bx"><div class="lk">Entstandene Schäden</div>${['Gebäude €', 'bewegl. Sachen €', 'Tierverluste Stk.'].map((l) => `<div class="ll">${l}<span></span></div>`).join('')}</div>
      <div class="bx"><div class="lk">Personen</div>${['verletzt', 'getötet', 'Name'].map((l) => `<div class="ll">${l}<span></span></div>`).join('')}</div>
      <div class="bx"><div class="lk">Behörden / Vorgesetzte</div><div class="c2">${['Gemeinde', 'BH', 'AKLR', 'Polizei', 'GFK', 'AFK', 'BFK', 'LFK'].map(bx).join('')}</div></div></div>
    <h4 class="sh">ALARMIERUNG &amp; ANGABEN</h4>
    <div class="frow"><div class="fl" style="flex:2"><div class="lk">Alarm durch</div><div class="row">${bx('LAWZ/BAWZ')}${bx('Sonstige: ____________')}</div></div>${line('KFZ-Kennzeichen', 1)}${line('Wassermenge (m³)', 1)}</div>
    <div class="frow">${line('Geschädigte (Name, Adresse)', 1)}${line('Anmerkung', 1)}</div>
    <div class="hint">Bericht innerhalb von drei Tagen im Dienstweg vorlegen. Wenn erforderlich, weiteres Blatt anschließen. Kästchen ankreuzen (immer nur eines!). Je Einsatz nur einen Bericht ausfüllen.</div>
    <div class="grow1"></div>
    <div class="sigs"><div><div class="sl"></div><div class="sk">Einsatzleiter</div></div>${APP.logos.stamp ? `<img src="${APP.logos.stamp}" style="height:16mm;opacity:.9">` : ''}<div style="text-align:right"><div class="sl"></div><div class="sk">Kommandant</div><b>${esc(sig(27))}</b></div></div>
    <div class="foot">Rückseite: Gruppeneinteilung &amp; eingesetzte Fahrzeuge · Verbleibt bei der Feuerwehr</div></section>`;
}
function pageRueck() {
  const C = APP.C, S = APP.S;
  const b = S.kommando.beauftragte;
  let kt = '';
  for (let i = 0; i < 8; i++) {
    const c = (k) => (k && k.f ? `<td>☐ ${esc(k.f)}</td><td class="kd">${esc(k.dg)}</td><td class="b">${esc(k.nach)}</td><td>${esc(k.vor)}</td>` : '<td colspan="4"></td>');
    kt += `<tr>${c(b[i])}${c(b[i + 8])}</tr>`;
  }
  const fz = S.kommando.fahrzeuge.filter((f) => f.name);
  const fzRows = [...fz.map((f) => f.name), '', '', ''].slice(0, Math.max(fz.length + 1, 4));
  return `<section class="pg eb">${pHead(ffName() + ' · MANNSCHAFTSLISTE', 'GRUPPENEINTEILUNG', C.jahr)}
    <h4 class="sh">KOMMANDO &amp; BEAUFTRAGTE</h4><table class="kt">${kt}</table>
    ${C.zuege.map((z) => zugBlock(z, true)).join('')}
    <h4 class="sh">EINGESETZTE FAHRZEUGE</h4>
    <table class="eg"><tr><th style="width:22%">Fahrzeug</th><th>Fahrer (Name)</th><th style="width:22%">Gefahrene km</th></tr>${fzRows.map((f) => `<tr><td class="b">${esc(f)}</td><td></td><td></td></tr>`).join('')}</table></section>`;
}
