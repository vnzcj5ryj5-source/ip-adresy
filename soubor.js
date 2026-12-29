// Čtení souborů a hledání IP adres. Vše běží v zařízení, soubor se nikam neodesílá.
{
const msg = t => Object.assign(Error(t), { user: true });
const is4 = s => s.split('.').every(n => +n < 256 && String(+n) === n);
const norm6 = s => { try { return new URL(`http://[${s}]/`).hostname.slice(1, -1); } catch { return null; } };

// Vrátí { ip: { count, lines } }; stejná IPv6 v různém zápisu se počítá jako jedna adresa.
const findIps = (text, found = new Map()) => {
  found.invalid ||= new Set();
  text = text.replace(/[\[(]([.:])[\])]/g, '$1'); // zápis 1[.]2[.]3[.]4
  const add = (ip, line, at) => {
    const f = found.get(ip) || { count: 0, lines: [] };
    f.count++;
    if (f.lines.length < 3) {
      const from = line.length > 220 ? Math.max(0, at - 90) : 0;
      const t = line.slice(from, from + 220).replace(/<[^>]*>?/g, ' ').replace(/\s+/g, ' ').trim();
      if (t && !f.lines.includes(t)) f.lines.push(t);
    }
    found.set(ip, f);
  };
  for (const line of text.split(/\r\n|\r|\n/)) {
    for (const m of line.matchAll(/(^|[^\d.])((?:\d{1,3}\.){3}\d{1,3})(?!\d|\.\d)/g)) is4(m[2]) ? add(m[2], line, m.index) : found.invalid.add(m[2]);
    if (line.includes(':')) for (const m of line.matchAll(/(^|[^\w:.])([0-9a-f]{0,4}(?::[0-9a-f]{0,4}){2,8})(?![\w])/gi)) {
      let s = m[2]; if (s.endsWith(':') && !s.endsWith('::')) s = s.slice(0, -1);
      const g = s.split(':').filter(Boolean);
      // Vynechá časy (12:30:45), adresy MAC a krátké shluky, které IPv6 jen připomínají.
      if (g.length < 3 && !(g[0]?.length >= 3)) continue;
      if (g.length > 5 && g.every(x => x.length === 2)) continue;
      const ip = norm6(s); if (ip && !ip.startsWith('::ffff:')) add(ip, line, m.index);
    }
  }
  return found;
};

const decode = b => {
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch { return new TextDecoder('windows-1250').decode(b); }
};
const xml = b => new DOMParser().parseFromString(decode(b), 'application/xml');
const tags = (n, t) => [...n.getElementsByTagNameNS('*', t)];

const excel = z => {
  const ss = z['xl/sharedStrings.xml'] ? tags(xml(z['xl/sharedStrings.xml']), 'si').map(si => tags(si, 't').map(t => t.textContent).join('')) : [];
  const dates = new Set();
  if (z['xl/styles.xml']) {
    const st = xml(z['xl/styles.xml']), own = {};
    for (const f of tags(st, 'numFmt')) own[f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
    const xfs = tags(st, 'cellXfs')[0];
    if (xfs) tags(xfs, 'xf').forEach((x, i) => { const id = +x.getAttribute('numFmtId'); if ((id >= 14 && id <= 22) || /[ydh]/i.test((own[id] || '').replace(/\[[^\]]*\]|"[^"]*"/g, ''))) dates.add(String(i)); });
  }
  const out = [];
  for (const n of Object.keys(z).filter(n => /^xl\/worksheets\/[^/]+\.xml$/.test(n)).sort()) for (const row of tags(xml(z[n]), 'row')) {
    out.push(tags(row, 'c').map(c => {
      const t = c.getAttribute('t'), v = tags(c, 'v')[0]?.textContent ?? '';
      if (t === 's') return ss[+v] ?? '';
      if (t === 'inlineStr') return tags(c, 't').map(x => x.textContent).join('');
      if (v && (!t || t === 'n') && dates.has(c.getAttribute('s'))) return new Date(Math.round((+v - 25569) * 86400) * 1000).toISOString().slice(0, 19).replace('T', ' ').replace(' 00:00:00', '');
      return v;
    }).filter(Boolean).join(' | '));
  }
  return out.join('\n');
};
const paragraphs = (b, names) => { const d = xml(b); return names.flatMap(n => tags(d, n)).map(p => p.textContent).join('\n'); };

const pdf = async (bytes, askPassword) => {
  const lib = await import('./pdf.min.mjs');
  lib.GlobalWorkerOptions.workerSrc = new URL('pdf.worker.min.mjs', document.baseURI).href;
  const task = lib.getDocument({ data: bytes, isEvalSupported: false, verbosity: 0 });
  task.onPassword = (set, reason) => askPassword(reason === 2).then(p => p == null ? task.destroy() : set(p));
  let doc; try { doc = await task.promise; } catch (e) { throw msg(e?.name === 'InvalidPDFException' ? 'Soubor PDF je poškozený.' : 'Soubor PDF se nepodařilo otevřít.'); }
  let out = '', chars = 0;
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i); let last = null;
    for (const t of (await page.getTextContent()).items) {
      if (t.str === undefined) continue;
      chars += t.str.trim().length;
      if (t.str) {
        const [, , , , x, y] = t.transform, h = t.height || 8;
        if (last) out += Math.abs(y - last.y) > h / 2 ? (out.endsWith('\n') ? '' : '\n') : x - last.end > h * .15 || x < last.end - h ? ' ' : '';
        out += t.str; last = { y, end: x + t.width };
      }
      if (t.hasEOL) { out += '\n'; last = null; }
    }
    out += '\n'; page.cleanup();
  }
  await task.destroy();
  if (!chars) throw msg('PDF neobsahuje text, je to nejspíš naskenovaný obrázek. Stáhněte si z banky originální PDF nebo CSV.');
  // IPv6 zalomená v buňce na další řádek
  return out.replace(/((?:[0-9a-f]{1,4}:){2,})[ \t]*\n[ \t]*(?=(?:[0-9a-f]{1,4}:)*[0-9a-f]{1,4}(?:\s|$))/gi, '$1');
};

const toText = async (b, ask, depth = 0) => {
  const at = (...x) => x.every((v, i) => b[i] === v);
  if (at(0x25, 0x50, 0x44, 0x46)) return pdf(b, ask);
  if (at(0x50, 0x4b, 3, 4)) {
    let z; try { z = fflate.unzipSync(b); } catch { throw msg('Archiv se nepodařilo otevřít. Může být poškozený nebo chráněný heslem.'); }
    if (z['xl/workbook.xml']) return excel(z);
    if (z['xl/workbook.bin']) throw msg('Formát XLSB neumím číst. Uložte soubor jako XLSX nebo CSV.');
    if (z['word/document.xml']) return Object.keys(z).filter(n => /^word\/(document|header\d*|footer\d*|footnotes)\.xml$/.test(n)).map(n => paragraphs(z[n], ['p'])).join('\n');
    if (z['content.xml']) return paragraphs(z['content.xml'], ['p', 'h']);
    if (depth) return '';
    const out = [], bad = [];
    for (const [n, d] of Object.entries(z)) if (d.length && !n.startsWith('__MACOSX')) try { out.push(await toText(d, ask, 1)); } catch (e) { bad.push(`${n}: ${e.user ? e.message : 'nelze přečíst'}`); }
    if (!out.length) throw msg('V archivu není soubor, který umím přečíst. ' + bad.join(' '));
    const t = new String(out.join('\n')); t.bad = bad; return t;
  }
  if (at(0xd0, 0xcf, 0x11, 0xe0)) throw msg('Starý formát Office (XLS, DOC) nebo soubor Office s heslem neumím číst. Uložte ho jako XLSX, CSV nebo PDF bez hesla.');
  if (at(0xff, 0xd8) || at(0x89, 0x50) || at(0x47, 0x49, 0x46) || String.fromCharCode(...b.slice(4, 8)) === 'ftyp') throw msg('Z obrázku ani videa adresy přečíst neumím. Nahrajte PDF, Excel, CSV nebo textový soubor.');
  const t = decode(b);
  if (t.slice(0, 4000).includes('\0')) throw msg('Tento typ souboru neumím přečíst. Nahrajte PDF, Excel, CSV nebo textový soubor.');
  return t;
};

self.Soubor = { findIps, read: async (file, ask) => {
  if (!file.size) throw msg('Soubor je prázdný.');
  if (file.size > 60e6) throw msg('Soubor je větší než 60 MB. Rozdělte ho prosím na menší.');
  const text = await toText(new Uint8Array(await file.arrayBuffer()), ask);
  return { found: findIps(String(text)), bad: text.bad || [] };
} };
}
