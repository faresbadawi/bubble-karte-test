// Vorschau für PDF, Word, Excel, Text und Zip. Läuft ganz auf dem Gerät.
export const sorte = (name, typ = '') => { const e = (/\.([a-z0-9]{1,5})$/i.exec(name || '')?.[1] || '').toLowerCase();
  return e == 'pdf' || typ == 'application/pdf' ? 'pdf' : e == 'docx' || /wordprocessingml/.test(typ) ? 'word' : e == 'xlsx' || e == 'xlsm' || /spreadsheetml/.test(typ) ? 'excel' : e == 'csv' ? 'csv' : e == 'txt' || e == 'md' || typ == 'text/plain' ? 'text' : e == 'zip' ? 'zip' : null };
const neu = (zu, tag, kl, t) => { const e = document.createElement(tag); if (kl) e.className = kl; if (t != null) e.textContent = t; zu?.append(e); return e };

// ---- Zip lesen (Word- und Excel-Dateien sind auch Zip-Dateien)
async function zip(blob) {
  const b = new Uint8Array(await blob.arrayBuffer()), v = new DataView(b.buffer), txt = new TextDecoder(); let e = b.length - 22;
  while (e >= 0 && e > b.length - 66000 && v.getUint32(e, true) != 0x06054b50) e--;
  if (e < 0 || v.getUint32(e, true) != 0x06054b50) throw Error('kein Zip');
  const L = new Map(); let p = v.getUint32(e + 16, true);
  for (let n = v.getUint16(e + 10, true); n-- && p + 46 <= b.length && v.getUint32(p, true) == 0x02014b50;) {
    const nl = v.getUint16(p + 28, true); L.set(txt.decode(b.subarray(p + 46, p + 46 + nl)), { m: v.getUint16(p + 10, true), z: v.getUint32(p + 20, true), g: v.getUint32(p + 24, true), o: v.getUint32(p + 42, true) });
    p += 46 + nl + v.getUint16(p + 30, true) + v.getUint16(p + 32, true) }
  const roh = async n => { const x = L.get(n); if (!x) return null; const a = x.o + 30 + v.getUint16(x.o + 26, true) + v.getUint16(x.o + 28, true), d = b.subarray(a, a + x.z); if (x.m == 0) return d; if (x.m != 8) throw Error('Packart');
    const r = new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(), t = []; let s = 0;
    for (; ;) { const { done, value } = await r.read(); if (done) break; s += value.length; if (s > 6e7) { r.cancel(); throw Error('zu groß') } t.push(value) }
    const g = new Uint8Array(s); let q = 0; for (const c of t) { g.set(c, q); q += c.length } return g };
  return { L, roh, xml: async n => { const d = await roh(n); return d && new DOMParser().parseFromString(txt.decode(d), 'application/xml') } } }
const alle = (e, n) => [...e.getElementsByTagNameNS('*', n)], kind = (e, n) => [...(e?.children || [])].find(c => c.localName == n), wert = (e, n = 'val') => e && [...e.attributes].find(a => a.localName == n)?.value;

// ---- Word
async function word(blob, ziel, max) {
  const z = await zip(blob), x = await z.xml('word/document.xml'); if (!x) throw Error('kein Word'); const rel = {}, rx = await z.xml('word/_rels/document.xml.rels'); if (rx) for (const r of alle(rx, 'Relationship')) rel[r.getAttribute('Id')] = r.getAttribute('Target');
  let n = 0; const bilder = [];
  const absatz = (p, zu) => { const pr = kind(p, 'pPr'), st = wert(kind(pr, 'pStyle')) || '', h = /^(heading|berschrift|Überschrift)\s*(\d)/i.exec(st), titel = /^Tit(le|el)$/i.test(st), e = neu(zu, h || titel ? 'h' + Math.min(4, titel ? 1 : +h[2] + 1) : 'p', kind(pr, 'numPr') ? 'pkt' : ''); e.dir = 'auto';
    const j = wert(kind(pr, 'jc')); if (/center|right|end/.test(j || '')) e.style.textAlign = j == 'center' ? 'center' : 'end';
    for (const r of alle(p, 'r')) { const q = kind(r, 'rPr'), an = k => { const y = kind(q, k); return y && !/^(0|false|none)$/.test(wert(y) || '') }, s = neu(null, 'span'); if (an('b')) s.style.fontWeight = '700'; if (an('i')) s.style.fontStyle = 'italic'; if (an('u')) s.style.textDecoration = 'underline';
      for (const c of r.children) { if (c.localName == 't') s.append(c.textContent); else if (c.localName == 'tab') s.append('\u2003'); else if (c.localName == 'br') s.append(neu(null, 'br')); else if (c.localName == 'drawing') for (const g of alle(c, 'blip')) { const w = rel[wert(g, 'embed')], ty = /\.(png|jpe?g|gif|webp)$/i.exec(w || '')?.[1].toLowerCase(); if (ty && bilder.length < 30) { const m = neu(s, 'img'); m.alt = ''; bilder.push(z.roh('word/' + w.replace(/^\/?(word\/)?/, '')).then(d => new Promise(ja => { if (!d) return ja(); const f = new FileReader(); f.onload = () => { m.src = f.result; ja() }; f.readAsDataURL(new Blob([d], { type: 'image/' + ty.replace('jpg', 'jpeg') })) })).catch(() => { })) } } }
      if (s.childNodes.length) e.append(s) }
    if (!e.childNodes.length) e.append(neu(null, 'br')) };
  const block = (o, zu) => { for (const c of o.children) { if (n > max) return; if (c.localName == 'p') { n++; absatz(c, zu) } else if (c.localName == 'tbl') { const t = neu(neu(zu, 'div', 'breit'), 'table'); for (const r of [...c.children].filter(q => q.localName == 'tr')) { n++; const y = neu(t, 'tr'); for (const d of [...r.children].filter(q => q.localName == 'tc')) { const td = neu(y, 'td'), sp = +wert(kind(kind(d, 'tcPr'), 'gridSpan')); if (sp > 1) td.colSpan = Math.min(sp, 60); block(d, td) } } } else if (c.localName == 'sdt') { const i = kind(c, 'sdtContent'); if (i) block(i, zu) } } };
  block(alle(x, 'body')[0], ziel); await Promise.all(bilder); return n > max }

// ---- Excel und CSV
const tabelle = (zu, zeilen, kopf) => { const t = neu(neu(zu, 'div', 'breit'), 'table'), b = Math.max(0, ...zeilen.map(r => r.length)); if (kopf) { const r = neu(t, 'tr'); neu(r, 'th'); for (let i = 0; i < b; i++) neu(r, 'th', 0, spalte(i)) } zeilen.forEach((r, i) => { const y = neu(t, 'tr'); if (kopf) neu(y, 'th', 0, i + 1); for (let k = 0; k < b; k++) { const c = neu(y, 'td', typeof r[k] == 'number' ? 'zahl' : '', r[k] == null ? '' : typeof r[k] == 'number' ? r[k].toLocaleString('de-DE', { maximumFractionDigits: 4, useGrouping: Math.abs(r[k]) >= 1e4 }) : r[k]); c.dir = 'auto' } }) };
const spalte = i => (i > 25 ? spalte(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + i % 26), nr = s => [...s].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
async function excel(blob, ziel, zMax, sMax, blaetter) {
  const z = await zip(blob), wb = await z.xml('xl/workbook.xml'); if (!wb) throw Error('kein Excel'); const rel = {}; for (const r of alle(await z.xml('xl/_rels/workbook.xml.rels'), 'Relationship')) rel[r.getAttribute('Id')] = 'xl/' + r.getAttribute('Target').replace(/^\/?(xl\/)?/, '');
  const sx = await z.xml('xl/sharedStrings.xml'), S = sx ? alle(sx, 'si').map(s => alle(s, 't').filter(t => t.parentNode.localName != 'rPh').map(t => t.textContent).join('')) : [];
  const st = await z.xml('xl/styles.xml'), eig = {}; if (st) for (const f of alle(st, 'numFmt')) eig[f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
  const X = st ? alle(st, 'cellXfs')[0] : null, art = X ? [...X.children].map(c => { const i = +c.getAttribute('numFmtId'), f = (eig[i] || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''); return i >= 14 && i <= 17 || /[yd]/i.test(f) ? 'd' + (/h/i.test(f) ? 'z' : '') : i == 22 ? 'dz' : i >= 18 && i <= 21 || /h/i.test(f) ? 'z' : i == 9 || i == 10 || /%/.test(f) ? '%' : /€/.test(eig[i] || '') ? '€' : '' }) : [];
  const ab = /^(1|true)$/.test(alle(wb, 'workbookPr')[0]?.getAttribute('date1904') || '') ? 1462 : 0; let gekuerzt = false, bl = alle(wb, 'sheet').filter(s => !/hidden/i.test(s.getAttribute('state') || ''));
  if (bl.length > blaetter) { bl = bl.slice(0, blaetter); gekuerzt = true }
  for (const s of bl) { const d = await z.xml(rel[wert(s, 'id')] || ''); if (!d) continue; if (blaetter > 1) neu(ziel, 'h3', 0, s.getAttribute('name')); const R = [];
    for (const r of alle(d, 'row')) { const i = (+r.getAttribute('r') || R.length + 1) - 1; if (i >= zMax) { gekuerzt = true; break } while (R.length <= i) R.push([]);
      for (const c of r.children) { const k = nr(/^[A-Z]+/.exec(c.getAttribute('r') || '')?.[0] || spalte(R[i].length)); if (k >= sMax) { gekuerzt = true; continue } const t = c.getAttribute('t'), v = kind(c, 'v')?.textContent, f = art[+c.getAttribute('s')] || ''; let w = null;
        if (t == 's') w = S[+v]; else if (t == 'inlineStr') w = alle(c, 't').map(q => q.textContent).join(''); else if (t == 'b') w = v == '1' ? 'Wahr' : 'Falsch'; else if (t == 'str' || t == 'e' || t == 'd') w = v; else if (v != null && v !== '') { w = +v;
          if (f == '%') w = (w * 100).toLocaleString('de-DE', { maximumFractionDigits: 2 }) + '\u00a0%'; else if (f == '€') w = w.toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + '\u00a0€'; else if (f) { const D = new Date(Math.round((w + ab - 25569) * 1440) * 60000); w = [f[0] == 'd' && D.toLocaleDateString('de-DE', { timeZone: 'UTC' }), f.includes('z') && D.toLocaleTimeString('de-DE', { timeZone: 'UTC', hour: '2-digit', minute: '2-digit' })].filter(Boolean).join(' ') } }
        R[i][k] = w } }
    if (R.some(r => r.length)) tabelle(ziel, R, blaetter > 1); else neu(ziel, 'p', 0, 'Leeres Blatt') }
  return gekuerzt }
const csv = (t, zMax) => { const e = t.split(/\r?\n/, 1)[0], tr = [';', '\t', ','].sort((a, b) => e.split(b).length - e.split(a).length)[0], R = [[]]; let w = '', q = false; for (let i = 0; i < t.length && R.length <= zMax; i++) { const c = t[i]; if (q) { if (c == '"') { if (t[i + 1] == '"') { w += c; i++ } else q = false } else w += c } else if (c == '"') q = true; else if (c == tr) { R.at(-1).push(w); w = '' } else if (c == '\n') { R.at(-1).push(w); w = ''; R.push([]) } else if (c != '\r') w += c } if (w || R.at(-1).length) R.at(-1).push(w); return R.filter(r => r.length).slice(0, zMax) };

// ---- PDF
let P; const pdf = async blob => { P ??= import('./pdf/pdf.min.mjs').then(m => { m.GlobalWorkerOptions.workerSrc = new URL('./pdf/pdf.worker.min.mjs', import.meta.url).href; return m }); return (await P).getDocument({ data: new Uint8Array(await blob.arrayBuffer()), isEvalSupported: false }).promise };
async function blattMalen(d, n, breite) { const s = await d.getPage(n), g = s.getViewport({ scale: 1 }), v = s.getViewport({ scale: Math.min(4, breite / g.width) }), c = document.createElement('canvas'); c.width = v.width; c.height = v.height; await s.render({ canvasContext: c.getContext('2d'), viewport: v }).promise; s.cleanup(); return c }

// Kleines Vorschaubild: gibt ein Element zurück oder null
export async function klein(blob, name) {
  const s = sorte(name, blob.type);
  if (s == 'pdf') { const d = await pdf(blob); try { const c = await blattMalen(d, 1, 420), i = neu(null, 'img'); i.src = c.toDataURL('image/jpeg', .85); i.alt = ''; return i } finally { d.destroy() } }
  const b = neu(null, 'div', 'papier');
  if (s == 'word') await word(blob, b, 30); else if (s == 'excel') await excel(blob, b, 25, 8, 1); else if (s == 'csv') tabelle(b, csv(await blob.slice(0, 1e5).text(), 25).map(r => r.slice(0, 8))); else if (s == 'text') neu(b, 'pre', 0, await blob.slice(0, 1500).text()).dir = 'auto'; else return null;
  return b }

// Ganze Vorschau in „ziel“: gibt false zurück, wenn es keine gibt
export async function gross(blob, name, ziel) {
  const s = sorte(name, blob.type); if (!s) return false;
  if (s == 'pdf') { const d = await pdf(blob), br = Math.min(1600, Math.max(320, ziel.clientWidth) * Math.min(2, devicePixelRatio || 1)), q = (await d.getPage(1)).getViewport({ scale: 1 }), offen = new IntersectionObserver(l => { for (const e of l) if (e.isIntersecting) { offen.unobserve(e.target); blattMalen(d, +e.target.dataset.n, br).then(c => { e.target.style.aspectRatio = c.width + '/' + c.height; e.target.replaceChildren(c) }).catch(() => { e.target.textContent = 'Seite nicht lesbar' }) } }, { root: ziel.closest('#seite'), rootMargin: '600px' });
    for (let n = 1; n <= Math.min(d.numPages, 300); n++) { const e = neu(ziel, 'div', 'pdfs'); e.dataset.n = n; e.setAttribute('role', 'img'); e.setAttribute('aria-label', 'Seite ' + n); e.style.aspectRatio = q.width + '/' + q.height; offen.observe(e) } if (d.numPages > 1) neu(ziel, 'p', 'nix', d.numPages + ' Seiten'); return true }
  if (s == 'zip') { const L = [...(await zip(blob)).L].filter(([n]) => !n.endsWith('/')); neu(ziel, 'p', 'nix', L.length + (L.length == 1 ? ' Datei' : ' Dateien') + ' im Zip-Ordner'); const u = neu(ziel, 'ul', 'zipl'); for (const [n, x] of L.slice(0, 300)) { const li = neu(u, 'li', 0, n); neu(li, 'small', 0, x.g < 1e6 ? Math.ceil(x.g / 1e3) + ' KB' : (x.g / 1e6).toLocaleString('de-DE', { maximumFractionDigits: 1 }) + ' MB') } return true }
  const b = neu(ziel, 'div', 'papier voll'); let k = false;
  try { if (s == 'word') k = await word(blob, b, 3000); else if (s == 'excel') k = await excel(blob, b, 300, 40, 10); else if (s == 'csv') { const r = csv(await blob.text(), 301); k = r.length > 300; tabelle(b, r.slice(0, 300), true) } else neu(b, 'pre', 0, (await blob.text()).slice(0, 2e5)).dir = 'auto' } catch (e) { b.remove(); throw e }
  if (k) neu(ziel, 'p', 'nix', 'Hier ist nur der Anfang zu sehen. Alles steht in der heruntergeladenen Datei.'); return true }
