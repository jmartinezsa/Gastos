// Lector mínimo de .xlsx/.xlsm (solo valores) sin librerías: zip + XML.
const XLSXLite = (() => {
  const td = new TextDecoder('utf-8');
  async function inflateRaw(bytes) {
    const ds = new DecompressionStream('deflate-raw');
    const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
    return new Uint8Array(await out.arrayBuffer());
  }
  async function unzip(buf, wanted) {
    const dv = new DataView(buf), u8 = new Uint8Array(buf);
    let eocd = -1;
    for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('El archivo no es un Excel válido');
    const n = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const files = {};
    for (let k = 0; k < n; k++) {
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = td.decode(u8.subarray(p + 46, p + 46 + nlen));
      p += 46 + nlen + elen + clen;
      if (wanted && !wanted(name)) continue;
      const lnl = dv.getUint16(off + 26, true), lel = dv.getUint16(off + 28, true);
      const data = u8.subarray(off + 30 + lnl + lel, off + 30 + lnl + lel + csize);
      files[name] = method === 0 ? data : await inflateRaw(data);
    }
    return files;
  }
  const xml = (bytes) => new DOMParser().parseFromString(td.decode(bytes), 'application/xml');
  function colNum(ref) { let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65) break; n = n * 26 + (c - 64); } return n; }
  async function read(buf, onlySheets) {
    const z = await unzip(buf, (nm) => nm === 'xl/workbook.xml' || nm === 'xl/_rels/workbook.xml.rels' || nm === 'xl/sharedStrings.xml' || nm.startsWith('xl/worksheets/sheet'));
    const wbx = xml(z['xl/workbook.xml']), rels = xml(z['xl/_rels/workbook.xml.rels']);
    const target = {};
    for (const r of rels.getElementsByTagName('Relationship')) target[r.getAttribute('Id')] = r.getAttribute('Target');
    const ss = [];
    if (z['xl/sharedStrings.xml']) {
      for (const si of xml(z['xl/sharedStrings.xml']).getElementsByTagName('si')) {
        let s = ''; for (const t of si.getElementsByTagName('t')) s += t.textContent; ss.push(s);
      }
    }
    const out = {};
    for (const sh of wbx.getElementsByTagName('sheet')) {
      const name = sh.getAttribute('name');
      if (onlySheets && !onlySheets.includes(name)) continue;
      const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let t = target[rid]; if (!t) continue;
      t = t.replace(/^\/?xl\//, '').replace(/^\//, '');
      const bytes = z['xl/' + t]; if (!bytes) continue;
      const doc = xml(bytes), rows = [];
      for (const row of doc.getElementsByTagName('row')) {
        const ri = +row.getAttribute('r'), arr = [];
        for (const c of row.getElementsByTagName('c')) {
          const ci = colNum(c.getAttribute('r')), ty = c.getAttribute('t');
          const v = c.getElementsByTagName('v')[0];
          let val = null;
          if (ty === 's') val = v ? ss[+v.textContent] : null;
          else if (ty === 'inlineStr') { const tt = c.getElementsByTagName('t')[0]; val = tt ? tt.textContent : null; }
          else if (ty === 'b') val = v ? v.textContent === '1' : null;
          else if (ty === 'str' || ty === 'e') val = v ? v.textContent : null;
          else val = v ? Number(v.textContent) : null;
          if (val !== null && val !== '') arr[ci - 1] = val;
        }
        rows[ri - 1] = arr;
      }
      out[name] = rows;
    }
    return out;
  }
  const serialToISO = (n) => {
    if (typeof n !== 'number') return n || '';
    const d = new Date(Math.round((n - 25569) * 86400000));
    return d.toISOString().slice(0, 10);
  };
  return { read, serialToISO };
})();
