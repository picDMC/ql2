/* Chuyển Word 97-2003 (.doc) sang .docx ngay trên trình duyệt, máy chủ chỉ nhận .docx.
   Giữ: chữ, phông/cỡ/màu/đậm/nghiêng/gạch chân, căn lề, thụt dòng, giãn dòng, tab, bảng (gộp ô, viền, nền), khổ giấy và lề.
   Không giữ: ảnh, đầu/chân trang, đánh số tự động, chú thích, khung chữ (báo lại cho người dùng). */
(function () {
  const BAD = 'Không đọc được file .doc này. Hãy mở bằng Word rồi Lưu thành .docx.';
  const view = (u) => new DataView(u.buffer, u.byteOffset, u.byteLength);

  // ---------- sprm (thuộc tính định dạng) ----------
  function sprms(u, fn) {
    const v = view(u);
    for (let o = 0; o + 2 <= u.length;) {
      const code = v.getUint16(o, true), spra = code >> 13;
      o += 2;
      let len = [1, 1, 2, 4, 2, 2, 0, 3][spra];
      if (spra === 6) {
        if (code === 0xd608) { len = v.getUint16(o, true) - 1; o += 2; } else { len = u[o]; o += 1; }
      }
      if (len < 0 || o + len > u.length) return;
      fn(code, u.subarray(o, o + len));
      o += len;
    }
  }
  const s16 = (a) => view(a).getInt16(0, true), u16 = (a) => view(a).getUint16(0, true);
  const hex = (a, o) => [0, 1, 2].map((i) => a[o + i].toString(16).padStart(2, '0')).join('');
  const ICO = ['auto', '000000', '0000ff', '00ffff', '00ff00', 'ff00ff', 'ff0000', 'ffff00', 'ffffff', '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'c0c0c0'];
  const HIGH = ['none', 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
  const TOGGLE = { 0x0835: 'b', 0x0836: 'i', 0x0837: 'strike', 0x083a: 'smallCaps', 0x083b: 'caps', 0x083c: 'vanish' };

  function applyChar(c, grpprl, style) {
    sprms(grpprl, (code, a) => {
      if (TOGGLE[code]) { const k = TOGGLE[code], x = a[0]; c[k] = x === 128 ? !!style[k] : x === 129 ? !style[k] : x === 1; }
      else if (code === 0x2a3e) c.u = a[0];
      else if (code === 0x4a43) c.sz = u16(a);
      else if (code === 0x4a4f) c.font = u16(a);
      else if (code === 0x6870) c.color = a[3] === 255 ? 'auto' : hex(a, 0);
      else if (code === 0x2a42) c.color = ICO[a[0]];
      else if (code === 0x2a48) c.va = a[0];
      else if (code === 0x2a0c) c.high = HIGH[a[0]];
      else if (code === 0x4a30) c.istd = u16(a);
      else if (code === 0x0800) c.del = a[0] === 1;
    });
    return c;
  }
  function applyPara(p, grpprl, data) {
    sprms(grpprl, (code, a) => {
      if (code === 0x2403 || code === 0x2461) p.jc = a[0];
      else if (code === 0x840f || code === 0x845e) p.left = s16(a);
      else if (code === 0x840e || code === 0x845d) p.right = s16(a);
      else if (code === 0x8411 || code === 0x8460) p.first = s16(a);
      else if (code === 0xa413) p.before = u16(a);
      else if (code === 0xa414) p.after = u16(a);
      else if (code === 0x6412) { p.line = s16(a); p.mult = view(a).getInt16(2, true); }
      else if (code === 0x2416) p.inTable = a[0];
      else if (code === 0x2417) p.rowEnd = a[0];
      else if (code === 0x6649) p.itap = view(a).getInt32(0, true);
      else if (code === 0x244b) p.cellEnd = a[0];
      else if (code === 0x244c) p.innerRowEnd = a[0];
      else if (code === 0x2405) p.keepLines = a[0];
      else if (code === 0x2406) p.keepNext = a[0];
      else if (code === 0x2407) p.breakBefore = a[0];
      else if (code === 0x460b) p.list = u16(a);
      else if (code === 0xc60d && a.length) {   // điểm tab
        const v = view(a), nDel = a[0], at = 1 + nDel * 2, nAdd = a[at] || 0;
        p.tabs = new Map(p.tabs);
        for (let i = 0; i < nDel; i++) p.tabs.delete(v.getInt16(1 + i * 2, true));
        for (let i = 0; i < nAdd; i++) p.tabs.set(v.getInt16(at + 1 + i * 2, true), a[at + 1 + nAdd * 2 + i]);
      } else if (code === 0x6646 && data) {     // thuộc tính lớn nằm ở luồng Data
        const at = view(a).getUint32(0, true), n = view(data).getUint16(at, true);
        applyPara(p, data.subarray(at + 2, at + 2 + n), null);
      } else if (((code >> 10) & 7) === 5) {
        (p.tap || (p.tap = [])).push([code, a]);   // nhóm sprm của bảng
      }
    });
    return p;
  }

  // ---------- bảng: định nghĩa một dòng ----------
  function brc80(a, o) {
    if (view(a).getUint32(o, true) === 0xffffffff || !a[o + 1]) return null;
    return { w: a[o], type: a[o + 1], color: ICO[a[o + 2]] || 'auto' };
  }
  const brc = (a, o) => (!a[o + 5] || a[o + 5] === 255 ? null : { w: a[o + 4], type: a[o + 5], color: a[o + 3] === 255 ? 'auto' : hex(a, o) });
  function rowDef(tap) {
    const r = { x: [], cells: [], borders: null, height: 0 };
    (tap || []).forEach(([code, a]) => {
      if (code === 0xd608) {
        const n = a[0], v = view(a);
        r.x = Array.from({ length: n + 1 }, (_, i) => v.getInt16(1 + i * 2, true));
        r.cells = Array.from({ length: n }, (_, i) => {
          const o = 1 + (n + 1) * 2 + i * 20;
          if (o + 20 > a.length) return { b: [null, null, null, null] };
          const f = v.getUint16(o, true);
          return { vm: (f >> 5) & 3, va: (f >> 7) & 3, b: [0, 1, 2, 3].map((k) => brc80(a, o + 4 + k * 4)) };
        });
      } else if (code === 0xd613 && a.length >= 48) r.borders = [0, 1, 2, 3, 4, 5].map((k) => brc(a, k * 8));
      else if (code === 0xd605 && a.length >= 24) r.borders = r.borders || [0, 1, 2, 3, 4, 5].map((k) => brc80(a, k * 4));
      else if (code === 0xd62f || code === 0xd620) {
        const b = code === 0xd62f ? brc(a, 3) : brc80(a, 3);
        for (let i = a[0]; i < Math.min(a[1], r.cells.length); i++) [0, 1, 2, 3].forEach((k) => { if (a[2] & (1 << k)) r.cells[i].b[k] = b; });
      } else if (code === 0xd612) for (let i = 0; i * 10 + 10 <= a.length; i++) { if (r.cells[i] && a[i * 10 + 7] !== 255) r.cells[i].fill = hex(a, i * 10 + 4); }
      else if (code === 0xd62b && r.cells[a[0]]) r.cells[a[0]].vm = a[1];
      else if (code === 0xd62c) for (let i = a[0]; i < Math.min(a[1], r.cells.length); i++) r.cells[i].va = a[3];
      else if (code === 0x9407) r.height = s16(a);
      else if (code === 0x3404) r.header = a[0];
    });
    return r;
  }

  // ---------- đọc cấu trúc .doc ----------
  function parse(buf) {
    const cfb = (name) => window.DtioExcel.cfbStream(buf, [name]);
    const doc = cfb('WordDocument');
    if (!doc) throw new Error(BAD);
    const dv = view(doc);
    if (dv.getUint16(0, true) !== 0xa5ec || dv.getUint16(2, true) < 0x00c1) throw new Error('File .doc quá cũ (trước Word 97). Hãy mở bằng Word rồi Lưu thành .docx.');
    const flags = dv.getUint16(10, true);
    if (flags & 0x100) throw new Error('File .doc có mật khẩu. Hãy bỏ mật khẩu rồi tải lại.');
    const table = cfb(flags & 0x200 ? '1Table' : '0Table'), data = cfb('Data');
    if (!table) throw new Error(BAD);
    const tv = view(table), pair = (i) => [dv.getUint32(154 + i * 8, true), dv.getUint32(158 + i * 8, true)];
    const ccp = dv.getUint32(76, true);

    // bảng mảnh chữ (piece table)
    let [o, len] = pair(33);
    const end = o + len;
    while (o < end && table[o] === 1) o += 3 + tv.getUint16(o + 1, true);
    if (table[o] !== 2) throw new Error(BAD);
    const lcb = tv.getUint32(o + 1, true), n = (lcb - 4) / 12;
    o += 5;
    const chars = [], w1252 = new TextDecoder('windows-1252');
    for (let i = 0; i < n; i++) {
      const a = tv.getUint32(o + i * 4, true), b = Math.min(tv.getUint32(o + i * 4 + 4, true), ccp);
      if (a >= ccp) break;
      let fc = tv.getUint32(o + (n + 1) * 4 + i * 8 + 2, true);
      const one = !!(fc & 0x40000000);
      fc &= 0x3fffffff;
      if (one) fc /= 2;
      const text = one ? w1252.decode(doc.subarray(fc, fc + b - a)) : null;
      for (let k = 0; k < b - a; k++) chars.push({ ch: one ? text[k] : String.fromCharCode(dv.getUint16(fc + k * 2, true)), fc: fc + k * (one ? 1 : 2) });
    }

    // trang định dạng (FKP) của ký tự và đoạn
    const runs = (index, isPara) => {
      const [at, size] = pair(index), count = (size - 4) / 8, out = [];
      for (let i = 0; i < count; i++) {
        const page = (tv.getUint32(at + (count + 1) * 4 + i * 4, true) & 0x3fffff) * 512, crun = doc[page + 511];
        for (let k = 0; k < crun; k++) {
          const a = dv.getUint32(page + k * 4, true), b = dv.getUint32(page + k * 4 + 4, true);
          const off = doc[page + (crun + 1) * 4 + k * (isPara ? 13 : 1)] * 2;
          let istd = 0, g = new Uint8Array(0);
          if (off) {
            let p = page + off;
            if (isPara) {
              let cb = doc[p] * 2 - 1;
              if (!doc[p]) { p += 1; cb = doc[p] * 2; }
              istd = dv.getUint16(p + 1, true); g = doc.subarray(p + 3, p + 1 + cb);
            } else g = doc.subarray(p + 1, p + 1 + doc[p]);
          }
          out.push({ a, b, istd, g });
        }
      }
      out.sort((x, y) => x.a - y.a);
      return (fc) => {
        let lo = 0, hi = out.length - 1;
        while (lo <= hi) { const m = (lo + hi) >> 1; if (fc < out[m].a) hi = m - 1; else if (fc >= out[m].b) lo = m + 1; else return out[m]; }
        return { istd: 0, g: new Uint8Array(0) };
      };
    };

    // phông chữ
    const fonts = [];
    let [f, flen] = pair(15);
    if (flen > 4) {
      const count = tv.getUint16(f, true);
      f += 4;
      for (let i = 0; i < count; i++) {
        let name = '';
        for (let p = f + 40; p + 1 < f + 1 + table[f]; p += 2) { const c = tv.getUint16(p, true); if (!c) break; name += String.fromCharCode(c); }
        fonts.push(name);
        f += table[f] + 1;
      }
    }

    // bảng kiểu (style sheet)
    const [s] = pair(1), cbStshi = tv.getUint16(s, true), cstd = tv.getUint16(s + 2, true), cbBase = tv.getUint16(s + 4, true), ftc = tv.getUint16(s + 14, true);
    const raw = [];
    let p = s + 2 + cbStshi;
    for (let i = 0; i < cstd; i++) {
      const cb = tv.getUint16(p, true), at = p + 2;
      p = at + cb;
      if (!cb) { raw.push(null); continue; }
      const stk = tv.getUint16(at + 2, true) & 15, base = tv.getUint16(at + 2, true) >> 4, cupx = tv.getUint16(at + 4, true) & 15;
      let q = at + cbBase;
      q += 4 + tv.getUint16(q, true) * 2;
      const upx = [];
      for (let k = 0; k < cupx && q + 2 <= p; k++) { q += (q - at) & 1; const l = tv.getUint16(q, true); upx.push(table.subarray(q + 2, q + 2 + l)); q += 2 + l; }
      raw.push({ stk, base, pg: stk === 1 && upx[0] ? upx[0].subarray(2) : null, cg: stk === 1 ? upx[1] : stk === 2 ? upx[0] : null });
    }
    const cache = new Map();
    const style = (i, depth = 0) => {
      if (cache.has(i)) return cache.get(i);
      const st = raw[i];
      let out = { p: {}, c: { sz: 20, font: ftc } };
      if (st && depth < 20) {
        const base = st.base !== 0xfff && st.base !== i ? style(st.base, depth + 1) : out;
        out = { p: st.pg ? applyPara({ ...base.p }, st.pg, data) : base.p, c: st.cg ? applyChar({ ...base.c }, st.cg, base.c) : base.c };
      }
      cache.set(i, out);
      return out;
    };

    // khổ giấy theo từng phần (section)
    const sections = [];
    const [sed, sedLen] = pair(6), ns = (sedLen - 4) / 16;
    for (let i = 0; i < ns; i++) {
      const g = { w: 12240, h: 15840, left: 1800, right: 1800, top: 1440, bottom: 1440 };
      const fc = tv.getInt32(sed + (ns + 1) * 4 + i * 12 + 2, true);
      if (fc > 0) sprms(doc.subarray(fc + 2, fc + 2 + dv.getUint16(fc, true)), (code, a) => {
        const k = { 0xb01f: 'w', 0xb020: 'h', 0xb021: 'left', 0xb022: 'right', 0x9023: 'top', 0x9024: 'bottom' }[code];
        if (k) g[k] = Math.abs(s16(a)); else if (code === 0x301d) g.landscape = a[0] === 2;
      });
      sections.push({ end: tv.getUint32(sed + (i + 1) * 4, true), g });
    }
    const hasHeader = dv.getUint32(84, true) > 2, hasNote = dv.getUint32(80, true) > 0;
    return { chars, chpx: runs(12, false), papx: runs(13, true), style, fonts, sections, data, hasHeader, hasNote };
  }

  // ---------- dựng WordprocessingML ----------
  const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  function rPr(c, fonts) {
    const f = fonts[c.font] ? esc(fonts[c.font]) : '';
    return '<w:rPr>' + (f ? `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>` : '')
      + ['b', 'i', 'caps', 'smallCaps', 'strike', 'vanish'].map((k) => (c[k] ? `<w:${k}/>` : '')).join('')
      + (c.color && c.color !== 'auto' ? `<w:color w:val="${c.color}"/>` : '')
      + `<w:sz w:val="${c.sz}"/><w:szCs w:val="${c.sz}"/>`
      + (c.high && c.high !== 'none' ? `<w:highlight w:val="${c.high}"/>` : '')
      + (c.u ? `<w:u w:val="${{ 2: 'words', 3: 'double', 4: 'dotted', 6: 'thick', 7: 'dash', 11: 'wave' }[c.u] || 'single'}"/>` : '')
      + (c.va ? `<w:vertAlign w:val="${c.va === 1 ? 'superscript' : 'subscript'}"/>` : '') + '</w:rPr>';
  }
  function pPr(p, sect) {
    const tabs = p.tabs && p.tabs.size ? '<w:tabs>' + [...p.tabs].sort((a, b) => a[0] - b[0]).map(([pos, tbd]) =>
      `<w:tab w:val="${['left', 'center', 'right', 'decimal', 'bar'][tbd & 7] || 'left'}"${['', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'][(tbd >> 3) & 7] ? ` w:leader="${['', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'][(tbd >> 3) & 7]}"` : ''} w:pos="${pos}"/>`).join('') + '</w:tabs>' : '';
    const ind = [['left', p.left], ['right', p.right], p.first < 0 ? ['hanging', -p.first] : ['firstLine', p.first]].filter((x) => x[1]).map(([k, v]) => ` w:${k}="${v}"`).join('');
    const sp = `<w:spacing w:before="${p.before || 0}" w:after="${p.after || 0}"` + (p.line ? ` w:line="${Math.abs(p.line)}" w:lineRule="${p.mult ? 'auto' : p.line < 0 ? 'exact' : 'atLeast'}"` : '') + '/>';
    const jc = { 1: 'center', 2: 'right', 3: 'both', 4: 'distribute' }[p.jc];
    return '<w:pPr>' + (p.keepNext ? '<w:keepNext/>' : '') + (p.keepLines ? '<w:keepLines/>' : '') + (p.breakBefore ? '<w:pageBreakBefore/>' : '')
      + tabs + sp + (ind ? `<w:ind${ind}/>` : '') + (jc ? `<w:jc w:val="${jc}"/>` : '') + (sect || '') + '</w:pPr>';
  }
  const sectPr = (g) => `<w:sectPr><w:pgSz w:w="${g.w}" w:h="${g.h}"${g.landscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${g.top}" w:right="${g.right}" w:bottom="${g.bottom}" w:left="${g.left}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
  const line = (tag, b) => (b ? `<w:${tag} w:val="${{ 3: 'double', 6: 'dotted', 7: 'dashed', 8: 'dotDash' }[b.type] || 'single'}" w:sz="${b.w || 4}" w:space="0" w:color="${b.color}"/>` : `<w:${tag} w:val="nil"/>`);

  function tableXml(rows) {
    const defs = rows.map((r) => {
      const d = rowDef(r.tap);
      if (d.x.length !== r.cells.length + 1) d.x = Array.from({ length: r.cells.length + 1 }, (_, i) => Math.round((i * 9000) / r.cells.length));
      return d;
    });
    const grid = [...new Set(defs.flatMap((d) => d.x))].sort((a, b) => a - b);
    const anyLine = defs.some((d) => (d.borders || []).some(Boolean) || d.cells.some((c) => c && c.b.some(Boolean)));
    let xml = '<w:tbl><w:tblPr>' + `<w:tblW w:w="${grid[grid.length - 1] - grid[0]}" w:type="dxa"/>` + (grid[0] ? `<w:tblInd w:w="${Math.max(0, grid[0] + 108)}" w:type="dxa"/>` : '')
      + (anyLine ? '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((t, k) => line(t, (defs[0].borders || [])[k] || { w: 4, type: 1, color: 'auto' })).join('') + '</w:tblBorders>' : '')
      + '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + grid.slice(1).map((x, i) => `<w:gridCol w:w="${x - grid[i]}"/>`).join('') + '</w:tblGrid>';
    rows.forEach((row, ri) => {
      const d = defs[ri], before = grid.indexOf(d.x[0]);
      const trPr = (before ? `<w:gridBefore w:val="${before}"/>` : '') + (d.height ? `<w:trHeight w:val="${Math.abs(d.height)}"${d.height < 0 ? ' w:hRule="exact"' : ''}/>` : '') + (d.header ? '<w:tblHeader/>' : '');
      xml += '<w:tr>' + (trPr ? `<w:trPr>${trPr}</w:trPr>` : '');
      row.cells.forEach((blocks, i) => {
        const c = d.cells[i] || { b: [null, null, null, null] }, span = grid.indexOf(d.x[i + 1]) - grid.indexOf(d.x[i]);
        const borders = d.borders || [], edge = (k, outer, inner) => c.b[k] || borders[outer ? k : inner];
        const b = [edge(0, ri === 0, 4), edge(1, i === 0, 5), edge(2, ri === rows.length - 1, 4), edge(3, i === row.cells.length - 1, 5)];
        xml += `<w:tc><w:tcPr><w:tcW w:w="${d.x[i + 1] - d.x[i]}" w:type="dxa"/>` + (span > 1 ? `<w:gridSpan w:val="${span}"/>` : '')
          + (c.vm === 3 ? '<w:vMerge w:val="restart"/>' : c.vm === 1 ? '<w:vMerge/>' : '')
          + (anyLine ? '<w:tcBorders>' + ['top', 'left', 'bottom', 'right'].map((t, k) => line(t, b[k])).join('') + '</w:tcBorders>' : '')
          + (c.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${c.fill}"/>` : '')
          + (c.va ? `<w:vAlign w:val="${c.va === 1 ? 'center' : 'bottom'}"/>` : '') + '</w:tcPr>' + (blocks.join('') || '<w:p/>') + '</w:tc>';
      });
      xml += '</w:tr>';
    });
    return xml + '</w:tbl>';
  }

  function build(d) {
    const body = [], stack = [], fields = [], lost = new Set();
    let runs = [], text = '', key = '', sec = 0;
    const flushRun = () => { if (text) runs.push(`<w:r>${key}${text}</w:r>`); text = ''; };
    const out = () => (stack.length ? stack[stack.length - 1].blocks : body);
    const closeTo = (depth) => {
      while (stack.length > depth) { const t = stack.pop(); if (t.cells.length) t.rows.push({ cells: t.cells }); if (t.rows.length) out().push(tableXml(t.rows)); out().push(...t.blocks); }
    };
    const add = (s, props) => { if (props !== key) { flushRun(); key = props; } text += s; };
    let last = '', lastRun = null, chp = null;
    d.chars.forEach(({ ch, fc }, cp) => {
      const par = d.papx(fc), code = ch.charCodeAt(0);
      // trường (field): chỉ giữ phần kết quả hiển thị
      if (code === 0x13) { fields.push(false); return; }
      if (code === 0x14) { if (fields.length) fields[fields.length - 1] = true; return; }
      if (code === 0x15) { fields.pop(); return; }
      if (fields.includes(false)) return;
      const run = d.chpx(fc);
      if (run !== lastRun || par !== last) {
        const base = d.style(par.istd).c, direct = applyChar({}, run.g, base);
        const styled = direct.istd != null ? { ...base, ...d.style(direct.istd).c } : base;
        chp = applyChar({ ...styled }, run.g, styled);
        lastRun = run; last = par;
      }
      const sect = d.sections[sec], sectionEnd = code === 0x0c && sect && cp === sect.end - 1 && sec < d.sections.length - 1;
      if (code === 0x0d || code === 0x07 || sectionEnd) {
        flushRun();
        const style = d.style(par.istd), p = applyPara({ ...style.p }, par.g, d.data);
        const depth = p.inTable || p.itap ? Math.max(1, p.itap || 1) : 0;
        closeTo(depth);
        while (stack.length < depth) stack.push({ rows: [], cells: [], blocks: [] });
        const top = stack[stack.length - 1];
        if (depth && ((code === 0x07 && p.rowEnd) || p.innerRowEnd)) { top.rows.push({ cells: top.cells, tap: p.tap }); top.cells = []; }
        else {
          if (p.list) lost.add('đánh số tự động');
          out().push('<w:p>' + pPr(p, sectionEnd ? sectPr(sect.g) : '') + (runs.join('') || `<w:r>${rPr(chp, d.fonts)}</w:r>`) + '</w:p>');
          if (depth && (code === 0x07 || p.cellEnd)) { top.cells.push(top.blocks); top.blocks = []; }
        }
        runs = []; key = '';
        if (sectionEnd) sec++;
        return;
      }
      if (chp.del) return;
      if (code === 0x01 || code === 0x08) { lost.add('ảnh/hình vẽ'); return; }
      const props = rPr(chp, d.fonts);
      if (code === 0x09) add('<w:tab/>', props);
      else if (code === 0x0b) add('<w:br/>', props);
      else if (code === 0x0c) add('<w:br w:type="page"/>', props);
      else if (code === 0x1e) add('<w:noBreakHyphen/>', props);
      else if (code >= 0x20) add(`<w:t xml:space="preserve">${esc(ch)}</w:t>`, props);
    });
    closeTo(0);
    if (d.hasHeader) lost.add('đầu/chân trang');
    if (d.hasNote) lost.add('chú thích cuối trang');
    const g = d.sections.length ? d.sections[d.sections.length - 1].g : { w: 11906, h: 16838, left: 1701, right: 1134, top: 1134, bottom: 1134 };
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    return {
      xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${body.join('')}${sectPr(g)}</w:body></w:document>`,
      lost: [...lost],
    };
  }

  async function convert(buf) {
    let d, res;
    try { d = parse(buf); res = build(d); } catch (e) { throw e instanceof RangeError || e instanceof TypeError ? new Error(BAD) : e; }
    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', enc = new TextEncoder();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
    const files = new Map(Object.entries({
      '[Content_Types].xml': `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ct}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${ct}styles+xml"/></Types>`,
      '_rels/.rels': `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
      'word/styles.xml': `${head}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
      'word/document.xml': res.xml,
    }).map(([k, v]) => [k, enc.encode(v)]));
    const blob = await window.QLDocx.zip(files);
    return { buf: await blob.arrayBuffer(), lost: res.lost };
  }

  // Nhận File .doc/.docx, trả {buf: nội dung .docx, name, lost}
  async function read(file) {
    if (!/\.docx?$/i.test(file.name)) throw new Error('Chỉ nhận file Word (.doc hoặc .docx).');
    if (file.size > 10e6) throw new Error('File Word tối đa 10 MB.');
    const buf = await file.arrayBuffer(), u = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
    const name = file.name.replace(/\.docx?$/i, '.docx');
    if (u[0] === 0x50 && u[1] === 0x4b) return { buf, name, lost: [] };          // đã là .docx (kể cả đặt nhầm đuôi)
    if (u[0] !== 0xd0 || u[1] !== 0xcf) throw new Error('File này không phải Word chuẩn (có thể là HTML/RTF đặt đuôi .doc). Hãy mở bằng Word rồi Lưu thành .docx.');
    return { ...(await convert(buf)), name };
  }

  window.QLDoc = { read, convert };
})();
