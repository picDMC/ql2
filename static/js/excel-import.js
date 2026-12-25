/* Nhập dữ liệu từ Excel (.xlsx/.xlsm/.csv) — module độc lập, không cần thư viện ngoài.
   - open(file)            : đọc file .xlsx/.xlsm/.xls/.csv (và bảng HTML đặt đuôi .xls), trả {names, load(i)}
   - findExported(wb)      : Trường hợp A — nhận diện sheet "Công trình" do chính phần mềm xuất ra
   - parseExported(sheet)  : đọc thẳng dự toán từ sheet đó (không cần khai báo cột)
   - mapDialog(wb,name)    : Trường hợp B — hộp thoại khai báo cột cho file làm thủ công
   - parseManual(sheet,o)  : đọc theo cột đã khai báo
   Kết quả parse là danh sách "dòng thô"; app.js chuyển thành dòng dự toán. */
(() => {
  'use strict';
  const td = new TextDecoder('utf-8');
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // ---------- ZIP + XLSX ----------
  async function inflateRaw(u8) {
    const s = new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  async function unzip(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(buf);
    let e = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
    if (e < 0) throw new Error('Không phải file .xlsx hợp lệ');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const files = new Map();
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true),
        el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      files.set(td.decode(u8.subarray(p + 46, p + 46 + nl)), { method, csize, off });
      p += 46 + nl + el + cl;
    }
    return {
      async read(name) {
        const f = files.get(name); if (!f) return null;
        const nl = dv.getUint16(f.off + 26, true), el = dv.getUint16(f.off + 28, true), s = f.off + 30 + nl + el;
        const data = u8.subarray(s, s + f.csize);
        return td.decode(f.method === 0 ? data : await inflateRaw(data));
      }
    };
  }
  const xml = t => new DOMParser().parseFromString(t, 'application/xml');
  const colNum = ref => { let n = 0; for (const ch of String(ref).replace(/\d+/g, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const colName = i => { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  async function openXlsx(buf) {
    const z = await unzip(buf);
    const wbTxt = await z.read('xl/workbook.xml'); if (!wbTxt) throw new Error('Không phải file Excel (.xlsx) hợp lệ');
    const wbX = xml(wbTxt), relX = xml((await z.read('xl/_rels/workbook.xml.rels')) || '<x/>');
    const rel = {}; relX.querySelectorAll('Relationship').forEach(r => { rel[r.getAttribute('Id')] = r.getAttribute('Target'); });
    const sheets = [...wbX.querySelectorAll('sheet')].map((s, i) => {
      const rid = s.getAttributeNS(RNS, 'id') || s.getAttribute('r:id'); let t = rel[rid] || `worksheets/sheet${i + 1}.xml`;
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      return { name: s.getAttribute('name') || ('Sheet' + (i + 1)), path: t };
    });
    if (!sheets.length) throw new Error('File Excel không có sheet nào');
    let ss = null;
    const sharedStrings = async () => {
      if (ss) return ss; ss = [];
      const t = await z.read('xl/sharedStrings.xml');
      if (t) xml(t).querySelectorAll('si').forEach(si => ss.push([...si.querySelectorAll('t')].filter(x => !x.closest('rPh')).map(x => x.textContent).join('')));
      return ss;
    };
    const cache = new Map();
    return {
      names: sheets.map(s => s.name),
      async load(i) {
        if (cache.has(i)) return cache.get(i);
        const sh = sheets[i], txt = await z.read(sh.path); if (!txt) throw new Error('Không đọc được sheet ' + sh.name);
        const S = await sharedStrings(), rows = []; let ri = 0, ncols = 0;
        xml(txt).querySelectorAll('sheetData > row').forEach(rw => {
          const rIdx = rw.getAttribute('r') ? parseInt(rw.getAttribute('r'), 10) - 1 : ri; ri = rIdx + 1;
          const arr = []; let ci = 0;
          rw.querySelectorAll(':scope > c').forEach(c => {
            const idx = c.getAttribute('r') ? colNum(c.getAttribute('r')) : ci; ci = idx + 1;
            const t = c.getAttribute('t'), vEl = c.querySelector('v'), fEl = c.querySelector('f');
            let v = vEl ? vEl.textContent : null;
            if (t === 's') v = v == null ? null : (S[+v] ?? '');
            else if (t === 'inlineStr') v = [...c.querySelectorAll('is t')].map(x => x.textContent).join('');
            else if (t === 'b') v = v === '1';
            else if (t === 'e') v = null;
            else if (t !== 'str' && v != null && v !== '') { const nn = Number(v); v = Number.isFinite(nn) ? nn : v; }
            const f = fEl && fEl.textContent ? fEl.textContent : null;
            if (v == null && !f) return;
            arr[idx] = { v, f }; if (idx + 1 > ncols) ncols = idx + 1;
          });
          rows[rIdx] = arr;
        });
        const sheet = { name: sh.name, rows, nrows: rows.length, ncols };
        cache.set(i, sheet); return sheet;
      }
    };
  }

  function parseCsv(text) {
    text = text.replace(/^\uFEFF/, '');
    const first = text.split('\n', 1)[0], delim = [';', '\t', ','].map(d => [d, first.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = []; let row = [], cur = '', q = false;
    const push = () => { row.push(cur); cur = ''; };
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === delim) push();
      else if (ch === '\n') { push(); rows.push(row); row = []; }
      else if (ch !== '\r') cur += ch;
    }
    if (cur !== '' || row.length) { push(); rows.push(row); }
    let ncols = 0;
    const out = rows.map(r => { const a = []; r.forEach((v, i) => { if (v !== '') { a[i] = { v, f: null }; if (i + 1 > ncols) ncols = i + 1; } }); return a; });
    return { name: 'CSV', rows: out, nrows: out.length, ncols };
  }


  // ---------- .xls cũ (OLE2 / BIFF8, có hỗ trợ BIFF5) ----------
  function readCfbStream(buf, wanted) {
    const u8 = new Uint8Array(buf), dv = new DataView(buf);
    const ss = 1 << dv.getUint16(0x1e, true), mss = 1 << dv.getUint16(0x20, true), cutoff = dv.getUint32(0x38, true);
    const END = 0xfffffffe, secOff = id => (id + 1) * ss;
    const nFat = dv.getUint32(0x2c, true), dirStart = dv.getUint32(0x30, true), mfStart = dv.getUint32(0x3c, true);
    let difat = []; for (let i = 0; i < 109; i++) { const v = dv.getUint32(0x4c + i * 4, true); if (v < 0xfffffffa) difat.push(v); }
    let dsec = dv.getUint32(0x44, true), guard = 0;
    while (dsec < 0xfffffffa && guard++ < 10000) {
      const o = secOff(dsec); if (o + ss > u8.length) break;
      for (let i = 0; i < ss / 4 - 1; i++) { const v = dv.getUint32(o + i * 4, true); if (v < 0xfffffffa) difat.push(v); }
      dsec = dv.getUint32(o + ss - 4, true);
    }
    const fat = [];
    difat.slice(0, nFat || difat.length).forEach(sec => { const o = secOff(sec); if (o + ss > u8.length) return; for (let i = 0; i < ss / 4; i++) fat.push(dv.getUint32(o + i * 4, true)); });
    const chain = (start, table) => { const out = []; let c = start, g = 0; while (c < 0xfffffffa && g++ < 1e6 && c < table.length) { out.push(c); c = table[c]; } return out; };
    const readChain = (start, size) => {
      const ids = chain(start, fat), out = new Uint8Array(ids.length * ss);
      ids.forEach((id, i) => { const o = secOff(id); out.set(u8.subarray(o, Math.min(o + ss, u8.length)), i * ss); });
      return size != null ? out.subarray(0, size) : out;
    };
    const dir = readChain(dirStart), ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength), ents = [];
    for (let o = 0; o + 128 <= dir.length; o += 128) {
      const nl = ddv.getUint16(o + 64, true); if (!nl) continue;
      let name = ''; for (let i = 0; i < (nl - 2) / 2; i++) name += String.fromCharCode(ddv.getUint16(o + i * 2, true));
      ents.push({ name, type: dir[o + 66], start: ddv.getUint32(o + 116, true), size: ddv.getUint32(o + 120, true) });
    }
    const ent = ents.find(e => e.type === 2 && wanted.includes(e.name)); if (!ent) return null;
    if (ent.size >= cutoff) return readChain(ent.start, ent.size);
    const root = ents.find(e => e.type === 5); if (!root) return null;
    const mini = readChain(root.start, root.size);
    const mfRaw = readChain(mfStart), mdv = new DataView(mfRaw.buffer, mfRaw.byteOffset, mfRaw.byteLength), mfat = [];
    for (let i = 0; i + 4 <= mfRaw.length; i += 4) mfat.push(mdv.getUint32(i, true));
    const ids = chain(ent.start, mfat), out = new Uint8Array(ids.length * mss);
    ids.forEach((id, i) => out.set(mini.subarray(id * mss, id * mss + mss), i * mss));
    return out.subarray(0, ent.size);
  }

  function openXls(buf) {
    const wb = readCfbStream(buf, ['Workbook', 'Book']);
    if (!wb) throw new Error('Không đọc được dữ liệu Excel trong file .xls (có thể không phải file Excel)');
    const dv = new DataView(wb.buffer, wb.byteOffset, wb.byteLength), n = wb.length;
    const recs = []; // {id, o, len}
    for (let o = 0; o + 4 <= n;) { const id = dv.getUint16(o, true), len = dv.getUint16(o + 2, true); recs.push({ id, o: o + 4, len }); o += 4 + len; }
    let codepage = 1252, biff8 = true; const sheets = []; const sstChunks = [];
    const dec8 = b => { try { return new TextDecoder('windows-' + codepage).decode(b); } catch (_) { return Array.from(b, c => String.fromCharCode(c)).join(''); } };
    const ustr = (o, lenBytes) => { // XLUnicodeString: cch(1|2) flags chars
      const cch = lenBytes === 1 ? wb[o] : dv.getUint16(o, true); o += lenBytes; const fl = wb[o++];
      if (fl & 8) o += 2; if (fl & 4) o += 4;
      return (fl & 1) ? Array.from({ length: cch }, (_, i) => String.fromCharCode(dv.getUint16(o + i * 2, true))).join('') : Array.from(wb.subarray(o, o + cch), c => String.fromCharCode(c)).join('');
    };
    let seenBof = false;
    for (let i = 0; i < recs.length; i++) {
      const r = recs[i];
      if (r.id === 0x0809) { if (seenBof) break; seenBof = true; biff8 = dv.getUint16(r.o, true) >= 0x0600; }
      else if (r.id === 0x002f) throw new Error('File .xls có mật khẩu/mã hoá — hãy mở bằng Excel, bỏ mật khẩu rồi lưu lại');
      else if (r.id === 0x0042) codepage = dv.getUint16(r.o, true);
      else if (r.id === 0x0085) {
        const pos = dv.getUint32(r.o, true), dt = wb[r.o + 5], cch = wb[r.o + 6];
        const name = biff8 ? ustr(r.o + 6, 1) : dec8(wb.subarray(r.o + 7, r.o + 7 + cch));
        if (dt === 0) sheets.push({ name, pos });
      } else if (r.id === 0x00fc) {
        sstChunks.push(wb.subarray(r.o, r.o + r.len));
        for (let j = i + 1; j < recs.length && recs[j].id === 0x003c; j++) sstChunks.push(wb.subarray(recs[j].o, recs[j].o + recs[j].len));
      } else if (r.id === 0x000a) break;
    }
    if (!sheets.length) throw new Error('File .xls không có sheet dữ liệu');
    // Bảng chuỗi dùng chung (SST), chuỗi có thể bị cắt ngang giữa các bản ghi CONTINUE
    const SST = [];
    if (sstChunks.length) {
      let ci = 0, p = 8, ch = sstChunks[0]; const cdv = () => new DataView(ch.buffer, ch.byteOffset, ch.byteLength);
      const next = () => { ci++; ch = sstChunks[ci]; p = 0; return !!ch; };
      const need = k => { while (ch && p + k > ch.length) { if (!next()) return false; } return !!ch; };
      const total = new DataView(sstChunks[0].buffer, sstChunks[0].byteOffset, sstChunks[0].byteLength).getUint32(4, true);
      for (let k = 0; k < total; k++) {
        if (!need(3)) break;
        const cch = cdv().getUint16(p, true), fl = ch[p + 2]; p += 3;
        let runs = 0, ext = 0;
        if (fl & 8) { need(2); runs = cdv().getUint16(p, true); p += 2; }
        if (fl & 4) { need(4); ext = cdv().getUint32(p, true); p += 4; }
        let wide = !!(fl & 1), left = cch, str = '';
        while (left > 0 && ch) {
          if (p >= ch.length) { if (!next()) break; wide = !!(ch[p] & 1); p++; continue; }
          const per = wide ? 2 : 1, take = Math.min(left, Math.floor((ch.length - p) / per)); if (take <= 0) { p = ch.length; continue; }
          if (wide) { const d = cdv(); for (let q = 0; q < take; q++) str += String.fromCharCode(d.getUint16(p + q * 2, true)); }
          else for (let q = 0; q < take; q++) str += String.fromCharCode(ch[p + q]);
          p += take * per; left -= take;
        }
        let skip = runs * 4 + ext;
        while (skip > 0 && ch) { if (p >= ch.length) { if (!next()) break; continue; } const t = Math.min(skip, ch.length - p); p += t; skip -= t; }
        SST.push(str);
      }
    }
    const rk = v => { let x; if (v & 2) x = v >> 2; else { const b = new DataView(new ArrayBuffer(8)); b.setUint32(4, (v & 0xfffffffc) >>> 0, true); x = b.getFloat64(0, true); } return (v & 1) ? x / 100 : x; };
    const cache = new Map();
    return {
      names: sheets.map(s => s.name),
      async load(idx) {
        if (cache.has(idx)) return cache.get(idx);
        const rows = []; let ncols = 0, lastF = null, depth = 0;
        const put = (r, c, v) => { if (v == null || v === '') return; (rows[r] || (rows[r] = []))[c] = { v, f: null }; if (c + 1 > ncols) ncols = c + 1; };
        for (let o = sheets[idx].pos; o + 4 <= n;) {
          const id = dv.getUint16(o, true), len = dv.getUint16(o + 2, true), d = o + 4; o = d + len;
          if (id === 0x0809) { depth++; continue; }
          if (id === 0x000a) { if (--depth <= 0) break; continue; }
          if (depth > 1) continue;   // bỏ qua biểu đồ lồng trong sheet
          const row = dv.getUint16(d, true), col = dv.getUint16(d + 2, true);
          if (id === 0x00fd) put(row, col, SST[dv.getUint32(d + 6, true)] ?? '');
          else if (id === 0x0204) { const cch = dv.getUint16(d + 6, true); put(row, col, biff8 ? ustr(d + 6, 2) : dec8(wb.subarray(d + 8, d + 8 + cch))); }
          else if (id === 0x0203) put(row, col, dv.getFloat64(d + 6, true));
          else if (id === 0x027e) put(row, col, rk(dv.getUint32(d + 6, true)));
          else if (id === 0x00bd) { const last = dv.getUint16(d + len - 2, true); for (let c = col, p = d + 4; c <= last && p + 6 <= d + len - 2; c++, p += 6) put(row, c, rk(dv.getUint32(p + 2, true))); }
          else if (id === 0x0205) { if (wb[d + 7] === 0) put(row, col, !!wb[d + 6]); }
          else if (id === 0x0006) {
            lastF = null;
            if (wb[d + 12] === 0xff && wb[d + 13] === 0xff) { const t = wb[d + 6]; if (t === 0) lastF = [row, col]; else if (t === 1) put(row, col, !!wb[d + 8]); }
            else put(row, col, dv.getFloat64(d + 6, true));
          } else if (id === 0x0207 && lastF) { put(lastF[0], lastF[1], biff8 ? ustr(d, 2) : dec8(wb.subarray(d + 2, d + 2 + dv.getUint16(d, true)))); lastF = null; }
        }
        const sheet = { name: sheets[idx].name, rows, nrows: rows.length, ncols };
        cache.set(idx, sheet); return sheet;
      }
    };
  }

  // File "xls" thực chất là bảng HTML (nhiều phần mềm/website xuất kiểu này)
  function parseHtmlTable(text) {
    const doc = new DOMParser().parseFromString(text, 'text/html'), t = doc.querySelector('table'); if (!t) return null;
    const rows = []; let ncols = 0;
    t.querySelectorAll('tr').forEach((tr, r) => {
      const arr = []; let c = 0;
      tr.querySelectorAll('td,th').forEach(td => { const v = td.textContent.replace(/\u00a0/g, ' ').trim(); if (v) { arr[c] = { v, f: null }; if (c + 1 > ncols) ncols = c + 1; } c += Math.max(1, +td.getAttribute('colspan') || 1); });
      rows[r] = arr;
    });
    return { name: 'HTML', rows, nrows: rows.length, ncols };
  }

  async function open(file) {
    const buf = await file.arrayBuffer(), u8 = new Uint8Array(buf.slice(0, 4));
    if (u8[0] === 0x50 && u8[1] === 0x4b) {
      if (typeof DecompressionStream === 'undefined') throw new Error('Trình duyệt quá cũ, không đọc được file Excel');
      return openXlsx(buf);
    }
    if (u8[0] === 0xd0 && u8[1] === 0xcf) return openXls(buf);
    const text = td.decode(buf);
    if (/^\s*</.test(text) && /<table/i.test(text)) { const h = parseHtmlTable(text); if (h) return { names: [h.name], load: async () => h }; }
    const sheet = parseCsv(text);
    return { names: [sheet.name], load: async () => sheet };
  }

  // ---------- Chuyển mã TCVN3 (ABC) → Unicode ----------
  const T3 = {};
  'A1:Ă A2:Â A3:Ê A4:Ô A5:Ơ A6:Ư A7:Đ A8:ă A9:â AA:ê AB:ô AC:ơ AD:ư AE:đ B5:à B6:ả B7:ã B8:á B9:ạ BB:ằ BC:ẳ BD:ẵ BE:ắ C6:ặ C7:ầ C8:ẩ C9:ẫ CA:ấ CB:ậ CC:è CE:ẻ CF:ẽ D0:é D1:ẹ D2:ề D3:ể D4:ễ D5:ế D6:ệ D7:ì D8:ỉ DC:ĩ DD:í DE:ị DF:ò E1:ỏ E2:õ E3:ó E4:ọ E5:ồ E6:ổ E7:ỗ E8:ố E9:ộ EA:ờ EB:ở EC:ỡ ED:ớ EE:ợ EF:ù F1:ủ F2:ũ F3:ú F4:ụ F5:ừ F6:ử F7:ữ F8:ứ F9:ự FA:ỳ FB:ỷ FC:ỹ FD:ý FE:ỵ'
    .split(' ').forEach(p => { const [h, ch] = p.split(':'); T3[String.fromCharCode(parseInt(h, 16))] = ch; });
  const T3RE = new RegExp('[' + Object.keys(T3).join('') + ']');
  // Lưu ý: font TCVN3 chữ HOA có dấu dùng chung mã với chữ thường (chỉ khác font) nên không phân biệt được;
  // chuỗi chỉ gồm chữ hoa ASCII (≥2 chữ) được đổi sang chữ HOA sau khi chuyển.
  function tcvn3(s) {
    s = String(s ?? ''); if (!T3RE.test(s)) return s;
    const out = s.replace(/[\u00a1-\u00fe]/g, c => T3[c] ?? c);
    const hasLower = /[a-z]/.test(s), upperCount = (s.match(/[A-Z]/g) || []).length;
    return (!hasLower && upperCount >= 2) ? out.toUpperCase() : out;
  }

  // ---------- Đọc giá trị ô ----------
  const txt = (c, conv) => { if (!c || c.v == null) return ''; let s = typeof c.v === 'number' ? String(c.v) : String(c.v).trim(); return conv ? tcvn3(s).trim() : s; };
  // Hiển thị số theo kiểu Việt Nam trong bảng xem trước: 1.234.567,89 (chấm = hàng nghìn/triệu/tỷ, phẩy = thập phân)
  function fmtVN(n) {
    if (!Number.isFinite(n)) return String(n);
    let s = String(Number(n.toPrecision(15)));
    if (/e/i.test(s)) s = n.toLocaleString('en-US', { useGrouping: false, maximumFractionDigits: 15 });
    const neg = s[0] === '-'; if (neg) s = s.slice(1);
    const [i, d] = s.split('.');
    return (neg ? '-' : '') + i.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (d ? ',' + d : '');
  }
  const cellDisp = (c, conv) => (c && typeof c.v === 'number') ? fmtVN(c.v) : txt(c, conv);
  function parseNum(s) {
    s = String(s).trim().replace(/\u2212/g, '-').replace(/\s|\u00a0/g, ''); if (!s) return null;
    if (s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(',', '.');
    else if (s.includes(',')) s = s.replace(',', '.');
    else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
    const v = parseFloat(s); return Number.isFinite(v) && /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(s) ? v : null;
  }
  // Ô số: {v: số|null, f: công thức|null}
  function numCell(c) {
    if (!c) return { v: null, f: null };
    const v = typeof c.v === 'number' ? c.v : (c.v == null || typeof c.v === 'boolean' ? null : parseNum(c.v));
    return { v, f: c.f || null };
  }
  const hasNum = x => x && (x.v != null || x.f);

  // ---------- Trường hợp A: file do chính phần mềm xuất ----------
  const norm = s => String(s || '').normalize('NFC').trim().toLowerCase();
  const isExportedSheet = sh => sh && norm(txt(sh.rows[4]?.[1])) === 'mã hiệu công tác' && norm(txt(sh.rows[4]?.[2])) === 'danh mục công tác';
  async function findExported(wb) {
    const order = wb.names.map((n, i) => i).sort((a, b) => (norm(wb.names[b]) === 'công trình') - (norm(wb.names[a]) === 'công trình'));
    for (const i of order) { const sh = await wb.load(i); if (isExportedSheet(sh)) return sh; if (norm(wb.names[i]) !== 'công trình') break; }
    return null;
  }
  function parseExported(sh) {
    const R = sh.rows, T = (r, c) => txt(R[r]?.[c]);
    const name = T(2, 0).replace(/^C[ÔO]NG TR[ÌI]NH\s*:\s*/i, '').trim(), hname = T(3, 0).replace(/^H[ẠA]NG M[ỤU]C\s*:\s*/i, '').trim();
    const items = []; let cur = null, nd = 0, skipped = 0;
    const closeCur = () => { if (cur && nd > 0) cur.qty = null; cur = null; nd = 0; };
    for (let r = 6; r < sh.nrows; r++) {
      if (!R[r]) continue;
      const stt = T(r, 0), code = T(r, 1);
      if (stt !== '' || code !== '') {
        closeCur();
        if (!code && !/^\d+$/.test(stt)) { skipped++; continue; }
        cur = { type: 'work', code, name: T(r, 2), unit: T(r, 3), drawing: T(r, 11), qty: numCell(R[r][10]) };
        items.push(cur);
      } else if (cur && (T(r, 2) !== '' || [4, 5, 6, 7, 8].some(c => hasNum(numCell(R[r][c]))))) {
        const [identical, length, width, height, factor] = [4, 5, 6, 7, 8].map(c => numCell(R[r][c]));
        items.push({ type: 'detail', note: T(r, 2), identical, length, width, height, factor }); nd++;
      }
    }
    closeCur();
    return { name, hname, items, skipped };
  }

  // ---------- File dự toán đầy đủ (GXD, Eta, G8, F1...): đọc thẳng công tác + hao phí vật liệu, nhân công, máy ----------
  // Sheet hao phí nhận ra bằng dòng tiêu đề (Mã, Tên/Thành phần hao phí, Đơn vị, Định mức), không phụ thuộc tên phần mềm.
  const plain = s => norm(s).replace(/đ/g, 'd').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
  const EST_SHEET = [/hao ?phi/, /phan tich/, /don gia (chi tiet|xay dung)/, /chiet tinh/], QTY_SHEET = [/^cong trinh$/, /tien luong/, /du thau/, /khoi luong/, /^du toan/];
  const EST_COLS = { stt: /^stt|^tt$/, code: /^ma\b/, name: /thanh phan hao phi|ten cong tac|danh muc cong tac|noi dung cong viec/, unit: /don vi/, total: /khoi luong hao phi|tong hao phi|hao phi vat tu/, norm: /dinh muc/, factor: /^he so/, qty: /^khoi luong/ };
  const CODE_MAIN = /^ma hieu cong tac$/;   // tiên lượng có nhiều cột "Mã...": ưu tiên mã công tác
  function headerOf(sh, need) {
    for (let r = 0; r < Math.min(sh.nrows, 30); r++) {
      const cols = {};
      (sh.rows[r] || []).forEach((c, i) => {
        const t = c && typeof c.v === 'string' ? plain(c.v) : ''; if (!t) return;
        for (const k in EST_COLS) if (cols[k] == null && EST_COLS[k].test(t)) { cols[k] = i; return; }
        if (CODE_MAIN.test(t)) cols.code = i;
      });
      if (need.every(k => cols[k] != null)) return { row: r, cols };
    }
    return null;
  }
  async function pickSheet(wb, names, need) {
    for (const re of names) for (let i = 0; i < wb.names.length; i++) {
      if (!re.test(plain(wb.names[i])) || / qt$/.test(plain(wb.names[i]))) continue;   // "... QT": bảng quyết toán
      const sh = await wb.load(i), head = headerOf(sh, need);
      if (head) return { sh, ...head };
    }
    return null;
  }
  const HM_RE = /^h[ạa]ng m[ụu]c\s*[:.\-]?\s*(.*)$/i, GROUP_RE = /^(?:[a-d]|[ivx]+|\d)?[\s.)\-]*(vat lieu|nhan cong|may(?: thi cong)?)\s*:?$/;
  // Trả { project, parts: [{ name, works: [{ code, name, unit, qty, res: [{ kind, code, name, unit, qty }] }] }] }
  function readParts(src, detail) {
    const { sh, row: head, cols: C } = src, parts = [], num = (row, k) => (C[k] == null ? null : numCell(row[C[k]]).v);
    let project = '', part = null, work = null, kind = '';
    const open = name => { part = parts.find(p => plain(p.name) === plain(name)); if (!part) parts.push(part = { name, works: [] }); work = null; };
    for (let r = 0; r < sh.nrows; r++) {
      const row = sh.rows[r]; if (!row) continue;
      const code = txt(row[C.code]), name = txt(row[C.name]).normalize('NFC').replace(/\s+/g, ' ').trim(), stt = C.stt == null ? '' : txt(row[C.stt]);
      const first = (row.find(c => c && typeof c.v === 'string' && c.v.trim()) || {}).v, title = String(first || '').normalize('NFC').replace(/\s+/g, ' ').trim();
      const hm = HM_RE.exec(title) || (code.toUpperCase() === 'HM' && [name, name.replace(HM_RE, '$1')]);
      if (hm) { open((hm[1] || title).trim()); continue; }
      const ct = /^c[ôo]ng tr[ìi]nh\s*:\s*(.+)$/i.exec(title); if (ct) { project = project || ct[1].trim(); continue; }
      if (r <= head || !name || name === '0' || code === '*' || /^stt$/i.test(stt)) continue;
      const g = GROUP_RE.exec(plain(name)); if (g && !code) { kind = g[1] === 'vat lieu' ? 'vl' : g[1] === 'nhan cong' ? 'nc' : 'm'; continue; }
      if (/^\d+$/.test(stt) && stt !== '0' && (code || !detail)) {
        if (!part) open('');
        part.works.push(work = { code: code || 'TT', name, unit: txt(row[C.unit]), qty: num(row, 'qty'), res: [] }); kind = ''; continue;
      }
      if (!detail || !work || !code || !kind) continue;
      const unit = txt(row[C.unit]); if (unit === '%' || !unit) continue;   // vật liệu khác, máy khác tính theo %
      const dm = num(row, 'norm'), k = num(row, 'factor');
      work.res.push({ kind, code, name, unit, total: num(row, 'total'), per: dm == null ? null : dm * (k == null ? 1 : k) });
    }
    return { project, parts: parts.filter(p => p.works.length) };
  }
  async function readEstimate(wb) {
    const src = await pickSheet(wb, EST_SHEET, ['code', 'name', 'unit', 'norm']); if (!src) return null;
    const est = readParts(src, true); if (!est.parts.some(p => p.works.some(w => w.res.length))) return null;
    const list = await pickSheet(wb, QTY_SHEET, ['code', 'name', 'unit', 'qty']), key = w => plain(w.code) + '|' + plain(w.name);
    if (list) {   // bảng tiên lượng: đủ công tác, đúng thứ tự, có khối lượng; ghép hao phí vào theo hạng mục + mã + tên
      const master = readParts(list, false), pool = new Map(), add = (k, w) => { if (!pool.has(k)) pool.set(k, []); pool.get(k).push(w); };
      est.parts.forEach(p => p.works.forEach(w => { add(plain(p.name) + '|' + key(w), w); }));
      const used = new Set(), take = k => { const w = (pool.get(k) || []).find(x => !used.has(x)); if (w) used.add(w); return w; };
      if (master.parts.length) {
        master.parts.forEach(p => p.works.forEach(w => { const d = take(plain(p.name) + '|' + key(w)); if (d) { w.res = d.res; if (w.qty == null) w.qty = d.qty; } }));
        est.parts.forEach(p => { const left = p.works.filter(w => !used.has(w)); if (!left.length) return; const m = master.parts.find(x => plain(x.name) === plain(p.name)); if (m) m.works.push(...left); else master.parts.push({ name: p.name, works: left }); });
        est.parts = master.parts; est.project = est.project || master.project;
      }
    }
    est.parts.forEach(p => p.works.forEach(w => { w.res = w.res.map(x => ({ kind: x.kind, code: x.code, name: x.name, unit: x.unit, qty: x.total != null ? x.total : x.per != null && w.qty != null ? x.per * w.qty : null })); }));
    return { ...est, sheet: src.sh.name, qtySheet: list ? list.sh.name : '' };
  }

  // Dòng đo bóc dạng văn bản: "Móng M1: 2 * 2,8 * 0,8 * 0,1 = 0,448" (hoặc dùng x / ×)
  // Trước dấu ":" = diễn giải; sau dấu ":" = các số nhân với nhau (phần sau dấu "=" là kết quả, bỏ qua).
  // 4 số → Số bộ phận · Dài · Rộng · Cao | 5 số → thêm Hệ số | 3 số → Dài · Rộng · Cao | 2 số → Dài · Rộng | 1 số → Dài
  // NUM cho phép dấu trừ đứng trước: "Trừ bê tông lót: - 1 x 1,152 x 0,01 = -0,0115"
  const NUM = '(?:[-\\u2212]\\s*)?\\d[\\d.,]*', SEP = '\\s*[*xX×✕]\\s*';
  const MEAS_RE = new RegExp('^\\s*(' + NUM + ')(?:' + SEP + '(' + NUM + '))*\\s*(?:=\\s*' + NUM + '\\s*)?$');
  function parseMeasureText(s) {
    s = String(s || ''); const i = s.indexOf(':'); if (i <= 0) return null;
    const label = s.slice(0, i).trim(), rest = s.slice(i + 1); if (!label || !MEAS_RE.test(rest)) return null;
    const nums = rest.split('=')[0].trim().split(new RegExp(SEP)).map(parseNum);
    if (nums.length > 5 || nums.some(v => v == null)) return null;
    const keys = { 1: ['length'], 2: ['length', 'width'], 3: ['length', 'width', 'height'], 4: ['identical', 'length', 'width', 'height'], 5: ['identical', 'length', 'width', 'height', 'factor'] }[nums.length];
    const d = { identical: { v: null, f: null }, length: { v: null, f: null }, width: { v: null, f: null }, height: { v: null, f: null }, factor: { v: null, f: null } };
    keys.forEach((k, j) => { d[k] = { v: nums[j], f: null }; });
    return { note: label, ...d };
  }

  // ---------- Trường hợp B: khai báo cột ----------
  function parseManual(sh, o) {
    const C = o.cols, R = sh.rows, conv = !!o.tcvn, items = []; let cur = null, skipped = 0;
    const end = Math.min(sh.nrows, o.end || sh.nrows);
    for (let r = Math.max(0, o.start - 1); r < end; r++) {
      const row = R[r]; if (!row) continue;
      const code = C.code >= 0 ? txt(row[C.code], conv) : '';
      const name = C.name >= 0 ? txt(row[C.name], conv) : '';
      const unit = C.unit >= 0 ? txt(row[C.unit], conv) : '';
      const qty = C.qty >= 0 ? numCell(row[C.qty]) : { v: null, f: null };
      const dims = o.measure ? ['identical', 'length', 'width', 'height', 'factor'].map(k => C[k] >= 0 ? numCell(row[C[k]]) : { v: null, f: null }) : [];
      const mt = !code && cur ? parseMeasureText(name) : null;
      if (code) {
        cur = { type: 'work', code, name, unit, drawing: '', qty };
        items.push(cur);
      } else if (mt) {
        cur.qty = { v: null, f: null };   // có dòng đo bóc ⇒ khối lượng công tác = tổng các dòng đo bóc
        items.push({ type: 'detail', ...mt });
      } else if (o.measure && cur && (dims.some(hasNum) || (cur.code && name))) {
        const [identical, length, width, height, factor] = dims;
        items.push({ type: 'detail', note: name, identical, length, width, height, factor });
      } else if (cur && cur.code && !unit && hasNum(qty)) {
        // Dòng diễn giải không theo dạng "nhãn: a x b x c" nhưng có số ở cột Khối lượng ⇒ vẫn là dòng chi tiết của công tác phía trên
        // (số đưa vào ô Dài ⇒ Khối lượng một bộ phận), KHÔNG tạo công tác mới có ô Khối lượng toàn bộ nhập tay.
        cur.qty = { v: null, f: null };
        items.push({ type: 'detail', note: name, identical: { v: null, f: null }, length: qty, width: { v: null, f: null }, height: { v: null, f: null }, factor: { v: null, f: null } });
      } else if (name || unit || hasNum(qty)) {
        // Chưa có mã hiệu ⇒ dòng "chờ": chưa biết là tiêu đề hay công tác thật (app.js: không đánh STT cho tới khi gõ mã)
        cur = { type: 'work', code: '', name, unit, drawing: '', qty };
        items.push(cur);
      } else if (row.some(x => x)) skipped++;
    }
    return { name: '', hname: '', items, skipped };
  }

  // ---------- Hộp thoại khai báo cột ----------
  const FIELDS = [
    ['code', 'Mã công việc', 'Không bắt buộc. Dòng chưa có mã chưa được đánh STT cho tới khi bạn gõ Mã hiệu định mức / mã tạm tính.'],
    ['name', 'Tên công việc', 'Nếu chọn: giữ nguyên tên trong file Excel, không tra cứu lại.'],
    ['unit', 'Đơn vị', 'Nếu chọn: giữ lại đơn vị tính đã quy đổi tùy chỉnh trong Excel.'],
    ['qty', 'Khối lượng', 'Bỏ trống nếu khối lượng nằm ở các dòng đo bóc dạng "Móng M1: 2 * 2,8 * 0,8 * 0,1".']
  ];
  const MEASURE = [['identical', 'Số bộ phận giống nhau'], ['length', 'Dài'], ['width', 'Rộng'], ['height', 'Cao'], ['factor', 'Hệ số cấu kiện']];
  const KEYS = { code: /^(mã|ma)\b|mã hiệu|mã công|mã cv|mã định mức/, name: /tên|danh mục|nội dung|công tác|công việc|diễn giải/, unit: /đơn vị|đvt|đ\.v\.t|đơn vị tính/, qty: /khối lượng|kl\b|số lượng|sl\b/ };

  function guess(sh, conv) {
    let best = -1, bestScore = 0;
    for (let r = 0; r < Math.min(sh.nrows, 25); r++) {
      const sc = (sh.rows[r] || []).filter(c => c && c.v != null && Object.values(KEYS).some(re => re.test(norm(txt(c, conv))))).length;
      if (sc > bestScore) { bestScore = sc; best = r; }
    }
    const cols = { code: -1, name: -1, unit: -1, qty: -1 };
    if (best >= 0 && bestScore >= 2) {
      (sh.rows[best] || []).forEach((c, i) => {
        if (!c) return; const t = norm(txt(c, conv));
        for (const k of ['code', 'unit', 'qty', 'name']) if (cols[k] < 0 && KEYS[k].test(t) && !(k === 'name' && KEYS.code.test(t))) { cols[k] = i; break; }
      });
    }
    if (best >= 0) { const i = (sh.rows[best] || []).findIndex(c => c && /khối lượng toàn bộ/.test(norm(txt(c, conv)))); if (i >= 0) cols.qty = i; }   // ưu tiên KL toàn bộ
    return { start: best >= 0 && bestScore >= 2 ? best + 2 : 1, cols };
  }

  // Dòng cuối thật sự có dữ liệu (bỏ các dòng trống định dạng ở cuối sheet)
  const lastUsed = sh => { for (let r = sh.nrows - 1; r >= 0; r--) if (sh.rows[r] && sh.rows[r].some(c => c)) return r + 1; return 0; };

  function mapDialog(wb, fileName, cfg = {}) {
    return new Promise(async resolve => {
      const first0 = cfg.sheet || 0; let sh = await wb.load(first0);
      const ov = document.createElement('div'); ov.className = 'xi-overlay'; ov.setAttribute('role', 'dialog'); ov.setAttribute('aria-modal', 'true');
      ov.innerHTML = `<div class="xi-box">
        <div class="xi-head"><b>${esc(cfg.title || 'Nhập dữ liệu từ Excel')}</b><span class="xi-file">${esc(fileName)}</span></div>
        <div class="xi-body">
          <div class="xi-row">
            <label>Bắt đầu lấy từ dòng <input id="xiStart" type="number" min="1" value="1"></label>
            <label>Đến dòng <input id="xiEnd" type="number" min="1" placeholder="hết"></label>
            <button type="button" id="xiLastBtn" class="xi-mini" title="Đặt &quot;Đến dòng&quot; = dòng cuối cùng có dữ liệu">Chọn dòng cuối</button>
            <span class="xi-total" id="xiTotal"></span>
          </div>
          <div class="xi-row">
            <label class="xi-chk"><input type="checkbox" id="xiTcvn"> Font TCVN3 — chuyển mã sang Unicode</label>
            <label class="xi-chk"><input type="checkbox" id="xiReplace"> Thay dữ liệu đang có</label>
            <label class="xi-chk" ${cfg.noMeasure ? 'hidden' : ''}><input type="checkbox" id="xiMeasure"> File có cột đo bóc (Số bộ phận / Dài / Rộng / Cao / Hệ số)</label>
          </div>
          <div class="xi-map" id="xiMap"></div>
          <div class="xi-hint">Bảng xem trước hiển thị toàn bộ file (cuộn để xem hết). Bấm số dòng = <b>bắt đầu</b> từ dòng đó · Shift+bấm số dòng = <b>kết thúc</b> ở dòng đó. Lăn chuột trên ô "Bắt đầu" / "Đến dòng" để chọn dòng đầu/cuối (giữ Shift: 10 dòng). Ở các ô chọn cột, gõ thẳng chữ cái (A, B, … AA) để chọn nhanh.</div>
          <div class="xi-preview" id="xiPrev"></div>
          <div class="xi-tabs" id="xiTabs" role="tablist" aria-label="Sheet">${wb.names.map((n, i) => `<button type="button" role="tab" class="xi-tab${i === first0 ? ' active' : ''}" data-i="${i}" aria-selected="${i === first0}" title="${esc(n)}">${esc(n)}</button>`).join('')}</div>
          <div class="xi-err" id="xiErr" hidden></div>
        </div>
        <div class="xi-foot"><span class="xi-info" id="xiInfo"></span><button type="button" id="xiCancel">Hủy</button><button type="button" id="xiOk" class="primary">Đồng ý</button></div>
      </div>`;
      document.body.appendChild(ov);
      const $ = s => ov.querySelector(s), start = $('#xiStart'), end = $('#xiEnd'), tcv = $('#xiTcvn'), meas = $('#xiMeasure'), err = $('#xiErr');
      const sel = {};
      const opts = () => '<option value="-1">— không dùng —</option>' + Array.from({ length: Math.min(sh.ncols, 60) }, (_, i) => `<option value="${i}">${colName(i)}</option>`).join('');
      function buildMap(keep) {
        const prev = {}; if (keep) for (const k in sel) prev[k] = sel[k].value;
        const fields = FIELDS.concat(meas.checked ? MEASURE.map(([k, l]) => [k, l, '']) : []);
        $('#xiMap').innerHTML = fields.map(([k, l, tip]) => `<label title="${esc(tip)}"><span>${esc(l)}</span><select data-k="${k}">${opts()}</select></label>`).join('');
        $('#xiMap').querySelectorAll('select').forEach(s => { sel[s.dataset.k] = s; if (prev[s.dataset.k] != null) s.value = prev[s.dataset.k]; });
      }
      const RH = 24; let lastFirst = -1;
      function renderPrev(force = true) {
        const box = $('#xiPrev'), conv = tcv.checked, st = +start.value || 1, en = +end.value || 0, total = lastUsed(sh), nc = Math.min(sh.ncols, 60);
        $('#xiTotal').textContent = `File có ${total} dòng · ${sh.ncols} cột`;
        end.placeholder = total ? `hết (${total})` : 'hết';
        const vh = box.clientHeight || 300, first = Math.max(0, Math.floor(box.scrollTop / RH) - 10), last = Math.min(total, first + Math.ceil(vh / RH) + 22);
        if (!force && Math.abs(first - lastFirst) < 5) return;
        lastFirst = first;
        let h = '<table><thead><tr><th></th>' + Array.from({ length: nc }, (_, i) => `<th>${colName(i)}</th>`).join('') + '</tr></thead><tbody>';
        if (first) h += `<tr class="xi-pad" style="height:${first * RH}px"><td colspan="${nc + 1}"></td></tr>`;
        for (let r = first; r < last; r++) {
          const n = r + 1, cls = n === st ? 'xi-start' : n < st || (en && n > en) ? 'xi-skip' : '';
          h += `<tr class="${cls}${en && n === en ? ' xi-end' : ''}"><th data-r="${n}" title="Bấm: bắt đầu từ dòng này · Shift+bấm: kết thúc ở dòng này">${n}</th>` +
            Array.from({ length: nc }, (_, i) => `<td>${esc(cellDisp(sh.rows[r]?.[i], conv))}</td>`).join('') + '</tr>';
        }
        if (last < total) h += `<tr class="xi-pad" style="height:${(total - last) * RH}px"><td colspan="${nc + 1}"></td></tr>`;
        box.innerHTML = h + '</tbody></table>';
      }
      // Cuộn bảng xem trước tới đúng dòng n (đặt dòng đó giữa khung nhìn)
      function scrollToRow(n) {
        const box = $('#xiPrev'), total = lastUsed(sh); n = Math.min(Math.max(1, n | 0), Math.max(1, total));
        box.scrollTop = Math.max(0, (n - 1) * RH - box.clientHeight / 2 + RH * 2);
        renderPrev(true);
      }
      const state = () => { const cols = {}; for (const k in sel) cols[k] = +sel[k].value; return { sheet: sh, replace: $('#xiReplace').checked, opts: { start: +start.value || 1, end: end.value ? +end.value : 0, cols, measure: meas.checked, tcvn: tcv.checked } }; };
      function info() { if (cfg.info) $('#xiInfo').textContent = cfg.info(state()); }
      function autoGuess() {
        const g = guess(sh, tcv.checked); start.value = g.start;
        for (const k in g.cols) if (sel[k]) sel[k].value = g.cols[k];
        renderPrev(); scrollToRow(g.start); info();
      }
      buildMap(false); autoGuess();
      let curSheet = first0, loading = false;   // thanh tab sheet kiểu Excel (thay cho droplist)
      $('#xiTabs').onclick = async e => {
        const b = e.target.closest('.xi-tab'); if (!b || loading || +b.dataset.i === curSheet) return;
        loading = true; curSheet = +b.dataset.i;
        $('#xiTabs').querySelectorAll('.xi-tab').forEach(x => { const on = x === b; x.classList.toggle('active', on); x.setAttribute('aria-selected', on); });
        try { sh = await wb.load(curSheet); } finally { loading = false; }
        $('#xiPrev').scrollTop = 0; $('#xiPrev').scrollLeft = 0; end.value = ''; buildMap(false); autoGuess();
      };
      [start, end].forEach(inp => inp.addEventListener('wheel', e => {
        e.preventDefault(); if (!e.deltaY) return;
        const total = Math.max(1, lastUsed(sh)), cur = +inp.value || (inp === end ? total : 1);
        inp.value = Math.min(total, Math.max(1, cur + Math.sign(e.deltaY) * (e.shiftKey ? 10 : 1)));
        inp.oninput(); info();
      }, { passive: false }));
      ov.addEventListener('input', info); ov.addEventListener('change', info);
      tcv.onchange = autoGuess;
      meas.onchange = () => buildMap(true);
      start.oninput = () => { renderPrev(); if (+start.value >= 1) scrollToRow(+start.value); };   // gõ dòng bắt đầu → bảng cuộn tới dòng đó
      end.oninput = () => { renderPrev(); if (+end.value >= 1) scrollToRow(+end.value); };       // gõ dòng kết thúc → bảng cuộn tới dòng đó
      $('#xiLastBtn').onclick = () => { const t = lastUsed(sh); if (t) { end.value = t; scrollToRow(t); info(); } };
      const onResize = () => renderPrev(true); window.addEventListener('resize', onResize);
      $('#xiPrev').addEventListener('scroll', () => renderPrev(false), { passive: true });
      $('#xiPrev').onclick = e => { const th = e.target.closest('th[data-r]'); if (!th) return; (e.shiftKey || e.ctrlKey || e.metaKey ? end : start).value = th.dataset.r; renderPrev(); info(); };
      const close = v => { document.removeEventListener('keydown', onKey, true); window.removeEventListener('resize', onResize); ov.remove(); resolve(v); };
      const onKey = e => { if (e.key === 'Escape') { e.stopPropagation(); close(null); } };
      document.addEventListener('keydown', onKey, true);
      $('#xiCancel').onclick = () => close(null);
      $('#xiOk').onclick = () => {
        const cols = {}; for (const k in sel) cols[k] = +sel[k].value;
        const fail = m => { err.textContent = m; err.hidden = false; };
        // Không bắt buộc cột Khối lượng: dòng đo bóc dạng "Móng M1: 2 * 2,8 * 0,8 * 0,1" tự tạo khối lượng.
        const used = Object.values(cols).filter(v => v >= 0);
        if (new Set(used).size !== used.length) return fail('Mỗi cột Excel chỉ nên gán cho một mục — có cột bị chọn trùng.');
        const s = +start.value; if (!(s >= 1)) return fail('Dòng bắt đầu phải từ 1 trở lên.');
        const e = end.value ? +end.value : 0; if (e && e < s) return fail('"Đến dòng" phải lớn hơn hoặc bằng dòng bắt đầu.');
        close(state());
      };
    });
  }

  window.DtioExcel = { cfbStream: readCfbStream, open, readEstimate, guess, findExported, parseExported, mapDialog, parseManual, tcvn3, _parseNum: parseNum, _parseMeasureText: parseMeasureText };
})();
