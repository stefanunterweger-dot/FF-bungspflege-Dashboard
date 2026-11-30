'use strict';
/* =====================================================================
   XLSX-Schicht: liest und patcht die .xlsm direkt auf XML-Ebene.
   Alles, was nicht ausdrücklich geändert wird (Makros, Formeln, Formate,
   Bilder, Druckbereiche), bleibt Byte für Byte erhalten.
   ===================================================================== */

const XML_ENT = { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'" };
function xmlUnesc(s) {
  return s.replace(/&(amp|lt|gt|quot|apos|#x[0-9a-fA-F]+|#\d+);/g, (m) => {
    if (XML_ENT[m]) return XML_ENT[m];
    if (m[1] === '#') {
      const code = m[2] === 'x' ? parseInt(m.slice(3, -1), 16) : parseInt(m.slice(2, -1), 10);
      return String.fromCodePoint(code);
    }
    return m;
  });
}
function xmlEsc(s) {
  return String(s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
function colToNum(c) { let n = 0; for (const ch of c) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function splitRef(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { col: m[1], c: colToNum(m[1]), r: +m[2] }; }

/* Text aus <is> / <si> (ohne Lautschrift <rPh>) */
function richText(inner) {
  inner = inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>|<t(?:\s[^>]*)?\/>/g;
  let m;
  while ((m = re.exec(inner))) out += m[1] ? xmlUnesc(m[1]) : '';
  return out;
}

class SheetDoc {
  constructor(xml, sst) {
    this.sst = sst || [];
    const a = xml.indexOf('<sheetData');
    const aEnd = xml.indexOf('>', a);
    const selfClosing = xml[aEnd - 1] === '/';
    this.head = xml.slice(0, aEnd + 1);
    if (selfClosing) {
      this.head = xml.slice(0, a) + '<sheetData>';
      this.inner = '';
      this.tail = '</sheetData>' + xml.slice(aEnd + 1);
    } else {
      const b = xml.indexOf('</sheetData>', aEnd);
      this.inner = xml.slice(aEnd + 1, b);
      this.tail = xml.slice(b);
    }
    this.rows = new Map(); // r -> {open, close, cells: [{c, ref, xml}] }
    this.order = [];
    const reRow = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
    let m;
    while ((m = reRow.exec(this.inner))) {
      const r = +(/\br="(\d+)"/.exec(m[1])[1]);
      const row = { attrs: m[1], cells: [] };
      if (m[3] !== undefined) {
        const reC = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;
        let mc;
        while ((mc = reC.exec(m[3]))) {
          const ref = /\br="([A-Z]+\d+)"/.exec(mc[1])[1];
          row.cells.push({ c: splitRef(ref).c, ref, xml: mc[0] });
        }
      }
      this.rows.set(r, row);
      this.order.push(r);
    }
    this.changed = false;
  }
  cell(ref) {
    const { r, c } = splitRef(ref);
    const row = this.rows.get(r);
    if (!row) return null;
    for (const x of row.cells) if (x.c === c) return x;
    return null;
  }
  /* Wert lesen: liefert Zahl, String, Boolean oder '' (leer) */
  get(ref) {
    const x = this.cell(ref);
    if (!x) return '';
    return SheetDoc.valueOf(x.xml, this.sst);
  }
  static valueOf(xml, sst) {
    const open = /^<c\b([^>]*?)\/?>/.exec(xml)[1];
    const tm = /\bt="([^"]*)"/.exec(open);
    const t = tm ? tm[1] : 'n';
    if (t === 'inlineStr') {
      const is = /<is>([\s\S]*?)<\/is>/.exec(xml);
      return is ? richText(is[1]) : '';
    }
    const vm = /<v>([\s\S]*?)<\/v>/.exec(xml);
    if (!vm) return '';
    const v = xmlUnesc(vm[1]);
    if (t === 's') return sst[+v] ?? '';
    if (t === 'str' || t === 'e') return v;
    if (t === 'b') return v === '1';
    const n = Number(v);
    return isNaN(n) ? v : n;
  }
  styleOf(ref) {
    const x = this.cell(ref);
    if (!x) return null;
    const m = /^<c\b[^>]*?\bs="(\d+)"/.exec(x.xml);
    return m ? m[1] : null;
  }
  _ensureRow(r) {
    let row = this.rows.get(r);
    if (!row) {
      row = { attrs: ` r="${r}"`, cells: [] };
      this.rows.set(r, row);
      this.order.push(r);
      this.order.sort((a, b) => a - b);
    }
    return row;
  }
  _put(ref, xmlBuilder) {
    const { r, c } = splitRef(ref);
    const row = this._ensureRow(r);
    let idx = row.cells.findIndex((x) => x.c === c);
    const old = idx >= 0 ? row.cells[idx].xml : null;
    const nx = xmlBuilder(old);
    if (old === nx) return;
    this.changed = true;
    if (idx >= 0) row.cells[idx].xml = nx;
    else {
      let pos = row.cells.findIndex((x) => x.c > c);
      if (pos < 0) pos = row.cells.length;
      row.cells.splice(pos, 0, { c, ref, xml: nx });
    }
  }
  /* Eingabezelle schreiben (überschreibt Inhalt, behält Format). value: Zahl | String | '' */
  set(ref, value, fallbackStyle) {
    this._put(ref, (old) => {
      let s = null;
      if (old) { const m = /^<c\b[^>]*?\bs="(\d+)"/.exec(old); if (m) s = m[1]; }
      if (s === null && fallbackStyle != null) s = fallbackStyle;
      const sa = s !== null ? ` s="${s}"` : '';
      if (value === '' || value === null || value === undefined) return `<c r="${ref}"${sa}/>`;
      if (typeof value === 'number' && isFinite(value)) return `<c r="${ref}"${sa}><v>${value}</v></c>`;
      const str = String(value);
      const sp = /^\s|\s$/.test(str) ? ' xml:space="preserve"' : '';
      return `<c r="${ref}"${sa} t="inlineStr"><is><t${sp}>${xmlEsc(str)}</t></is></c>`;
    });
  }
  /* zwischengespeicherten Formelwert setzen (Formel bleibt unverändert) */
  setCached(ref, value) {
    this._put(ref, (old) => {
      if (!old || !/<f[\s>\/]/.test(old)) return old ?? `<c r="${ref}"/>`;
      let open = /^<c\b[^>]*?>/.exec(old)[0];
      const selfC = open.endsWith('/>');
      if (selfC) return old;
      open = open.replace(/\st="[^"]*"/, '');
      const fm = /<f\b[^>]*\/>|<f\b[^>]*>[\s\S]*?<\/f>/.exec(old);
      const f = fm ? fm[0] : '';
      if (typeof value === 'number' && isFinite(value)) return `${open}${f}<v>${value}</v></c>`;
      open = open.replace(/>$/, ' t="str">');
      return `${open}${f}<v>${xmlEsc(value ?? '')}</v></c>`;
    });
  }
  /* kompletten Blattinhalt ersetzen (für den Kreuzerl-Speicher) */
  replaceAll(rowsMap) {
    this.rows = new Map();
    this.order = [];
    for (const r of [...rowsMap.keys()].sort((a, b) => a - b)) {
      const cells = rowsMap.get(r);
      const row = this._ensureRow(r);
      for (const [ref, xml] of cells) row.cells.push({ c: splitRef(ref).c, ref, xml });
      row.cells.sort((a, b) => a.c - b.c);
    }
    this.changed = true;
  }
  rawCellXml(ref) { const x = this.cell(ref); return x ? x.xml : null; }
  serialize() {
    if (!this.changed) return null;
    let inner = '';
    for (const r of this.order) {
      const row = this.rows.get(r);
      let attrs = row.attrs;
      if (row.cells.length) {
        const cmin = row.cells[0].c, cmax = row.cells[row.cells.length - 1].c;
        if (/\bspans="/.test(attrs)) {
          const m = /\bspans="(\d+):(\d+)"/.exec(attrs);
          const a = Math.min(+m[1], cmin), b = Math.max(+m[2], cmax);
          attrs = attrs.replace(/\bspans="\d+:\d+"/, `spans="${a}:${b}"`);
        }
        inner += `<row${attrs}>${row.cells.map((x) => x.xml).join('')}</row>`;
      } else inner += `<row${attrs}/>`;
    }
    return this.head + inner + this.tail;
  }
}

class Workbook {
  static async open(arrayBuffer) {
    const wb = new Workbook();
    wb.zip = await JSZip.loadAsync(arrayBuffer);
    const wbXml = await wb.zip.file('xl/workbook.xml').async('string');
    const relXml = await wb.zip.file('xl/_rels/workbook.xml.rels').async('string');
    const rels = {};
    for (const m of relXml.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = /\bId="([^"]+)"/.exec(m[0])[1];
      const target = /\bTarget="([^"]+)"/.exec(m[0])[1];
      rels[id] = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    }
    wb.sheetPath = {};
    wb.sheetNames = [];
    for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
      const name = xmlUnesc(/\bname="([^"]*)"/.exec(m[0])[1]);
      const rid = /\br:id="([^"]+)"/.exec(m[0])[1];
      wb.sheetPath[name] = rels[rid];
      wb.sheetNames.push(name);
    }
    wb.sst = [];
    const sstFile = wb.zip.file('xl/sharedStrings.xml');
    if (sstFile) {
      const x = await sstFile.async('string');
      for (const m of x.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) wb.sst.push(m[1] ? richText(m[1]) : '');
    }
    wb.docs = {};
    return wb;
  }
  has(name) { return !!this.sheetPath[name]; }
  async sheet(name) {
    if (!this.docs[name]) {
      const p = this.sheetPath[name];
      if (!p) throw new Error('Reiter „' + name + '“ fehlt in der Datei.');
      this.docs[name] = new SheetDoc(await this.zip.file(p).async('string'), this.sst);
    }
    return this.docs[name];
  }
  async media() {
    const out = [];
    for (const name of Object.keys(this.zip.files)) {
      if (/^xl\/media\/.+\.(png|jpe?g)$/i.test(name)) out.push({ name, blob: await this.zip.file(name).async('blob') });
    }
    return out;
  }
  async build() {
    for (const [name, doc] of Object.entries(this.docs)) {
      const xml = doc.serialize();
      if (xml) this.zip.file(this.sheetPath[name], xml, { createFolders: false });
    }
    // Excel soll beim Öffnen alles neu berechnen
    let wbXml = await this.zip.file('xl/workbook.xml').async('string');
    if (/<calcPr\b/.test(wbXml)) {
      if (!/fullCalcOnLoad="1"/.test(wbXml)) wbXml = wbXml.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
    } else wbXml = wbXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
    this.zip.file('xl/workbook.xml', wbXml, { createFolders: false });
    return this.zip.generateAsync({
      type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 },
      mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
    });
  }
}
