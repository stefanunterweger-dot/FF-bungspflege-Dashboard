'use strict';
/* =====================================================================
   OneDrive-Anbindung (Microsoft Graph): Datei direkt aus OneDrive öffnen
   und jede Änderung automatisch zurückschreiben – ohne Speichern-Knopf.
   Anmeldung über die eigene App-Registrierung (Client-ID in der App eintragen).
   ===================================================================== */
const LS = {
  get(k) { try { return localStorage.getItem(k) || ''; } catch { return ''; } },
  set(k, v) { try { if (v) localStorage.setItem(k, v); else localStorage.removeItem(k); } catch { /* egal */ } },
};
const OD = {
  pca: null, account: null, ready: false, error: '',
  scopes: ['Files.ReadWrite'],
  cfg() { return { clientId: LS.get('od.clientId').trim(), tenant: LS.get('od.tenant').trim() || 'common' }; },
  hosted() { return /^https?:$/.test(location.protocol); },
  redirectUri() { return location.origin + location.pathname; },
  async init() {
    this.ready = false; this.error = ''; this.pca = null; this.account = null;
    const c = this.cfg();
    if (!c.clientId || !this.hosted() || !window.msal) return;
    try {
      this.pca = new msal.PublicClientApplication({
        auth: { clientId: c.clientId, authority: 'https://login.microsoftonline.com/' + c.tenant, redirectUri: this.redirectUri(), navigateToLoginRequestUrl: false },
        cache: { cacheLocation: 'localStorage' },
      });
      await this.pca.initialize();
      const r = await this.pca.handleRedirectPromise();
      if (r && r.account) this.pca.setActiveAccount(r.account);
      this.account = this.pca.getActiveAccount() || this.pca.getAllAccounts()[0] || null;
      if (this.account) this.pca.setActiveAccount(this.account);
      this.ready = true;
    } catch (e) { console.warn(e); this.error = e.message || String(e); }
  },
  login() { LS.set('od.after', 'pick'); return this.pca.loginRedirect({ scopes: this.scopes, prompt: 'select_account' }); },
  async logout() { const a = this.account; LS.set('od.after', ''); this.account = null; if (this.pca && a) await this.pca.logoutRedirect({ account: a, postLogoutRedirectUri: this.redirectUri() }); },
  async token() {
    const req = { scopes: this.scopes, account: this.account };
    try { return (await this.pca.acquireTokenSilent(req)).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError || /interaction|login_required|consent/i.test(e.errorCode || e.message)) {
        LS.set('od.after', 'resume'); await this.pca.acquireTokenRedirect(req);
      }
      throw e;
    }
  },
  async api(path, opts = {}) {
    const t = await this.token();
    return fetch(path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path, { ...opts, headers: { Authorization: 'Bearer ' + t, ...(opts.headers || {}) } });
  },
  itemPath(od) { return `/drives/${encodeURIComponent(od.driveId)}/items/${encodeURIComponent(od.itemId)}`; },
};

/* ---------- Datei öffnen ---------- */
async function odPick() {
  if (!OD.ready || !OD.account) { odSetup(); return; }
  dialog('Datei aus OneDrive öffnen', `<input class="search" id="odQ" placeholder="Suchen (z. B. Jahresplan)…" value="xlsm" style="margin-bottom:10px"><div id="odList" class="list"><div class="empty">Suche…</div></div>`, '',
    (d) => { const q = $('#odQ', d); let t; q.addEventListener('input', () => { clearTimeout(t); t = setTimeout(() => odSearch(q.value), 400); }); odSearch(q.value); });
}
async function odSearch(q) {
  const box = $('#odList'); if (!box) return;
  try {
    const r = await OD.api(`/me/drive/root/search(q='${encodeURIComponent((q || 'xlsm').replace(/'/g, "''"))}')?$top=100`);
    if (!r.ok) throw new Error('HTTP ' + r.status);
    const items = ((await r.json()).value || []).filter((x) => x.file && /\.xlsm$/i.test(x.name)).sort((a, b) => (b.lastModifiedDateTime || '').localeCompare(a.lastModifiedDateTime || ''));
    box.innerHTML = items.length ? items.map((x) => `<div class="li" data-a="od-open" data-d="${esc(x.parentReference.driveId)}" data-i="${esc(x.id)}"><div class="main"><div class="t">📗 ${esc(x.name)}</div><div class="s">${esc((x.parentReference.path || '').replace(/^\/drive\/root:?/, 'OneDrive') || 'OneDrive')} · geändert ${new Date(x.lastModifiedDateTime).toLocaleString('de-AT')}</div></div></div>`).join('') : '<div class="empty">Keine .xlsm-Datei gefunden.</div>';
  } catch (e) { box.innerHTML = `<div class="note err">Suche nicht möglich: ${esc(e.message)}</div>`; }
}
async function odOpen(driveId, itemId, quiet) {
  try {
    if (!quiet) toast('Lade aus OneDrive…');
    const meta = await OD.api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`);
    if (!meta.ok) throw new Error('HTTP ' + meta.status);
    const it = await meta.json();
    const res = await fetch(it['@microsoft.graph.downloadUrl']);
    if (!res.ok) throw new Error('Download HTTP ' + res.status);
    const bytes = await res.arrayBuffer();
    closeDlg();
    await loadBytes(bytes, it.name, null, Date.parse(it.lastModifiedDateTime), { driveId, itemId, eTag: it.eTag, webUrl: it.webUrl });
    return true;
  } catch (e) { console.error(e); if (e && e.errorCode) return false; alert('Datei konnte nicht aus OneDrive geladen werden:\n' + e.message); return false; }
}

/* ---------- automatisch speichern ---------- */
let odTimer = null, odBusy = false, odAgain = false;
function odSchedule(ms = 2500) {
  if (!APP.od || APP.od.conflict) return;
  APP.odStatus = 'pending'; renderStatus();
  clearTimeout(odTimer); odTimer = setTimeout(odSaveNow, ms);
}
async function odSaveNow(force) {
  clearTimeout(odTimer);
  if (!APP.od || !APP.S) return;
  if (odBusy) { odAgain = true; return; }
  odBusy = true; APP.odStatus = 'saving'; renderStatus();
  try {
    const wb = await Workbook.open(APP.bytes);
    await writeModel(wb, APP.S);
    const blob = await wb.build();
    const headers = { 'Content-Type': 'application/octet-stream' };
    if (!force && APP.od.eTag) headers['If-Match'] = APP.od.eTag;
    const r = await OD.api(OD.itemPath(APP.od) + '/content', { method: 'PUT', headers, body: blob });
    if (r.status === 412) { APP.od.conflict = true; APP.odStatus = 'conflict'; renderStatus(); odConflict(); return; }
    if (r.status === 423) { APP.odStatus = 'locked'; renderStatus(); setTimeout(() => odSchedule(0), 30000); return; }
    if (!r.ok) throw new Error('HTTP ' + r.status);
    const it = await r.json();
    APP.od.eTag = it.eTag; APP.od.conflict = false;
    APP.bytes = await blob.arrayBuffer(); APP.lastModified = Date.parse(it.lastModifiedDateTime) || Date.now();
    APP.dirty = false; APP.odStatus = 'saved'; persist(); renderStatus();
  } catch (e) {
    console.warn(e); APP.odStatus = 'error'; renderStatus();
    if (!(e && e.errorCode)) setTimeout(() => odSchedule(0), 20000); // nochmal versuchen (z. B. kein Netz)
  } finally {
    odBusy = false;
    if (odAgain) { odAgain = false; odSchedule(500); }
  }
}
function odConflict() {
  dialog('Datei wurde woanders geändert', `<p>Die Datei <b>${esc(APP.fileName)}</b> wurde inzwischen woanders geändert (z. B. in Excel oder auf einem anderen Gerät).</p>
    <p class="mut small">„Neu laden“ holt den aktuellen Stand aus OneDrive – deine letzten Eingaben in der App, die noch nicht gespeichert waren, gehen dabei verloren.<br>„Meinen Stand speichern“ überschreibt die Datei mit dem Stand in der App – Änderungen von dort gehen verloren. (OneDrive hebt alte Versionen auf.)</p>`,
    `<button class="btn" data-a="od-reload">Neu laden</button><span class="grow"></span><button class="btn pri" data-a="od-force">Meinen Stand speichern</button>`);
}
/* Beim Zurückkehren in die App: wurde die Datei woanders geändert? */
async function odCheckRemote() {
  if (!APP.od || odBusy || APP.od.conflict) return;
  try {
    const r = await OD.api(OD.itemPath(APP.od) + '?$select=eTag,lastModifiedDateTime');
    if (!r.ok) return;
    const it = await r.json();
    if (it.eTag && it.eTag !== APP.od.eTag) {
      if (!APP.dirty) { await odOpen(APP.od.driveId, APP.od.itemId, true); toast('Neuer Stand aus OneDrive geladen'); }
      else { APP.od.conflict = true; APP.odStatus = 'conflict'; renderStatus(); odConflict(); }
    }
  } catch { /* offline */ }
}
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') odCheckRemote(); });

/* ---------- Einrichten ---------- */
function odSetup() {
  const c = OD.cfg();
  const url = OD.redirectUri();
  dialog('OneDrive verbinden', `
    ${!OD.hosted() ? '<div class="note err">OneDrive geht nur in der Online-Version der App (GitHub-Pages-Adresse), nicht als lokale Datei.</div>' : ''}
    <p class="small" style="margin-top:0">Einmalig: eine App-Registrierung in Microsoft Entra (Azure) – du kannst deine bestehende verwenden.</p>
    <div class="f"><label>Anwendungs-ID (Client-ID)</label><input id="odCid" value="${esc(c.clientId)}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" autocomplete="off"></div>
    <div class="f"><label>Mandant (leer = common)</label><input id="odTen" value="${esc(c.tenant === 'common' ? '' : c.tenant)}" placeholder="common · consumers · oder Tenant-ID"></div>
    <details class="small"><summary><b>So richtest du die App-Registrierung ein</b></summary><ol style="padding-left:18px;line-height:1.5">
      <li>entra.microsoft.com → App-Registrierungen → Neue Registrierung (oder bestehende öffnen)</li>
      <li>Unterstützte Kontotypen: für <b>privates OneDrive</b> „Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten“; für OneDrive der Firma reicht dein Mandant</li>
      <li>Authentifizierung → Plattform hinzufügen → <b>Single-Page-Anwendung</b> → Umleitungs-URI:<br><code style="word-break:break-all">${esc(url)}</code></li>
      <li>API-Berechtigungen → Microsoft Graph → Delegiert → <b>Files.ReadWrite</b> (und User.Read)</li>
      <li>Die Anwendungs-ID (Client-ID) oben eintragen → „Anmelden“</li></ol></details>`,
    `${OD.account ? '<button class="btn danger" data-a="od-logout">Abmelden</button>' : ''}<span class="grow"></span><button class="btn" data-a="dlg-close">Abbrechen</button><button class="btn pri" data-a="od-login" ${OD.hosted() ? '' : 'disabled'}>Anmelden</button>`);
}
async function odLoginFromForm() {
  const cid = $('#odCid').value.trim(), ten = $('#odTen').value.trim();
  if (!/^[0-9a-f-]{36}$/i.test(cid)) { alert('Bitte die Anwendungs-ID (Client-ID) im Format xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx eintragen.'); return; }
  const changedCfg = cid !== OD.cfg().clientId || (ten || 'common') !== OD.cfg().tenant;
  LS.set('od.clientId', cid); LS.set('od.tenant', ten);
  if (changedCfg || !OD.pca) await OD.init();
  if (!OD.pca) { alert('Anmeldung nicht möglich' + (OD.error ? ': ' + OD.error : '.')); return; }
  if (OD.account) { closeDlg(); odPick(); return; }
  await OD.login();
}
function renderStatus() {
  const el = $('#hdrSub'); if (!el || !APP.S) return;
  if (!APP.od) return;
  const st = { pending: '✎ Änderung… wird gleich gespeichert', saving: '⟳ speichert in OneDrive…', saved: '☁︎ in OneDrive gespeichert ✓', error: '⚠ nicht gespeichert – kein Netz? (neuer Versuch folgt)', conflict: '⚠ woanders geändert – bitte entscheiden', locked: '⚠ Datei gerade in Excel gesperrt – neuer Versuch in 30 s' }[APP.odStatus] || '☁︎ OneDrive';
  el.innerHTML = `${esc(APP.fileName)} · ${st}`;
  const b = $('#btnSave'); if (b) b.textContent = APP.odStatus === 'saved' ? '✓' : 'Speichern';
}
