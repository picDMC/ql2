/* Mẫu Word (.docx) riêng của dự án: tự nhận diện nhãn / ô trống rồi điền dữ liệu, giữ nguyên định dạng gốc.
   Không dùng thư viện ngoài: đọc/ghi zip bằng (De)CompressionStream có sẵn của trình duyệt. */
(function () {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const enc = new TextEncoder(), dec = new TextDecoder();

  // ---------- zip ----------
  const pipe = async (bytes, stream) => new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(stream)).arrayBuffer());
  async function unzip(buf) {
    const u = new Uint8Array(buf), v = new DataView(u.buffer, u.byteOffset, u.byteLength), bad = () => new Error('File không phải .docx hợp lệ.');
    let e = u.length - 22;
    while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw bad();
    const files = new Map();
    let p = v.getUint32(e + 16, true), total = 0;
    for (let i = v.getUint16(e + 10, true); i > 0; i--) {
      const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), raw = v.getUint32(p + 24, true), n = v.getUint16(p + 28, true), at = v.getUint32(p + 42, true);
      const name = dec.decode(u.subarray(p + 46, p + 46 + n));
      const start = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true), data = u.subarray(start, start + size);
      if ((total += raw) > 40e6) throw new Error('File mẫu quá lớn sau khi giải nén.');
      files.set(name, method === 8 ? await pipe(data, new DecompressionStream('deflate-raw')) : data);
      p += 46 + n + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    return files;
  }
  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc32 = (b) => { let c = 0xffffffff; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  async function zip(files) {
    const parts = [], central = [];
    let off = 0;
    const head = (len, fill) => { const b = new Uint8Array(len); fill(new DataView(b.buffer)); return b; };
    for (const [name, data] of files) {
      const nm = enc.encode(name), comp = await pipe(data, new CompressionStream('deflate-raw')), crc = crc32(data);
      const common = (v, o) => { v.setUint16(o, 20, true); v.setUint16(o + 2, 0x800, true); v.setUint16(o + 4, 8, true); v.setUint32(o + 6, 0x21 << 16, true); v.setUint32(o + 10, crc, true); v.setUint32(o + 14, comp.length, true); v.setUint32(o + 18, data.length, true); v.setUint16(o + 22, nm.length, true); };
      parts.push(head(30, (v) => { v.setUint32(0, 0x04034b50, true); common(v, 4); }), nm, comp);
      central.push(head(46, (v) => { v.setUint32(0, 0x02014b50, true); v.setUint16(4, 20, true); common(v, 6); v.setUint32(42, off, true); }), nm);
      off += 30 + nm.length + comp.length;
    }
    const size = central.reduce((a, b) => a + b.length, 0);
    return new Blob([...parts, ...central, head(22, (v) => { v.setUint32(0, 0x06054b50, true); v.setUint16(8, files.size, true); v.setUint16(10, files.size, true); v.setUint32(12, size, true); v.setUint32(16, off, true); })]);
  }

  // ---------- thao tác chữ trong đoạn văn ----------
  const all = (el, tag) => [...el.getElementsByTagNameNS(W, tag)];
  const kids = (el, tag) => [...el.children].filter((c) => c.namespaceURI === W && c.localName === tag);
  function segments(p) {
    const out = [];
    let pos = 0;
    for (const el of p.getElementsByTagNameNS(W, '*')) {
      if (el.parentNode.localName !== 'r') continue;
      const t = el.localName === 't' ? el.textContent : el.localName === 'tab' ? '\t' : el.localName === 'br' ? '\n' : null;
      if (t == null) continue;
      out.push({ el, t, a: pos, b: pos + t.length, edit: el.localName === 't' });
      pos += t.length;
    }
    return out;
  }
  const textOf = (p) => segments(p).map((s) => s.t).join('');
  const setT = (el, t) => { el.textContent = t; el.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); };
  // Thêm một run mới (không in đậm) sau run `after` hoặc cuối đoạn
  function addRun(p, text, after) {
    const d = p.ownerDocument, r = d.createElementNS(W, 'w:r'), base = after && kids(after, 'rPr')[0];
    if (base) { const pr = base.cloneNode(true); ['b', 'bCs'].forEach((n) => kids(pr, n).forEach((x) => x.remove())); r.append(pr); }
    const t = d.createElementNS(W, 'w:t'); setT(t, text); r.append(t);
    if (after) after.after(r); else p.append(r);
  }
  // Thay đoạn ký tự [a, b) bằng value, giữ định dạng của các run xung quanh
  function splice(p, a, b, value) {
    const segs = segments(p), hit = segs.filter((s) => s.edit && s.b > a && s.a < b);
    if (hit.length) {
      hit.forEach((s, i) => setT(s.el, s.t.slice(0, Math.max(0, a - s.a)) + (i ? '' : value) + s.t.slice(Math.max(0, b - s.a))));
      return;
    }
    // vị trí kẹp giữa các dấu Tab: chèn đúng chỗ, không đẩy chữ xuống cuối đoạn
    const next = segs.find((s) => s.a >= a);
    if (next) { const t = p.ownerDocument.createElementNS(W, 'w:t'); setT(t, value); next.el.before(t); return; }
    const prev = segs[segs.length - 1];
    addRun(p, value, prev && prev.el.parentNode);
  }
  const setAll = (p, value) => splice(p, 0, textOf(p).length, value);

  // ---------- dữ liệu -> nhãn ----------
  const DOTS = /^[\s….·_\-–]*$/;
  const PARTY_RE = [['tvqlda', /quản lý dự án|qlda/i], ['tvgs', /giám sát|tvgs/i], ['tvtk', /thiết kế/i], ['tn', /thí nghiệm/i], ['cdt', /chủ đầu tư/i], ['nttc', /nhà thầu|thi công/i]];
  const rx = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/ /g, '\\s+');

  function labelsOf(R, data, proj, number) {
    const f = data.f || {}, map = [];
    const val = (k) => { const v = f[k]; if (v == null || v === '') return ''; const t = R.fieldType(k); return t === 'date' ? R.fmtDate(v) : t === 'dt' ? R.fmtDT(v) : String(v); };
    const work = val('cong_viec_nghiem_thu') || val('ten_cong_viec') || val('doi_tuong_nghiem_thu');
    const add = (value, ...names) => { if (value) names.forEach((n) => map.push([n, String(value)])); };
    Object.keys(f).forEach((k) => add(val(k), R.fieldLabel(k)));
    add(work, 'Công việc nghiệm thu', 'Tên công việc nghiệm thu', 'Tên công việc', 'Đối tượng nghiệm thu');
    add(val('ten_vat_lieu'), 'Tên vật liệu', 'Vật liệu nghiệm thu', 'Đối tượng nghiệm thu');
    add(val('vi_tri'), 'Vị trí', 'Vị trí sử dụng');
    // nhật ký thi công: công việc và hao phí theo định mức TT38
    add(val('cong_viec'), 'Công việc thực hiện', 'Công việc thi công', 'Công việc triển khai trong ngày', 'Nội dung công việc', 'Nội dung thi công');
    add(val('nghiem_thu'), 'Công việc nghiệm thu trong ngày', 'Công tác nghiệm thu trong ngày', 'Nghiệm thu trong ngày');
    add(val('vat_lieu'), 'Vật liệu', 'Vật liệu sử dụng', 'Vật tư', 'Vật tư, vật liệu');
    add(val('nhan_cong'), 'Nhân công', 'Nhân lực', 'Nhân lực thi công', 'Tình hình nhân lực');
    add(val('may_thi_cong'), 'Máy thi công', 'Thiết bị', 'Thiết bị thi công', 'Máy móc, thiết bị', 'Máy móc, thiết bị thi công');
    add(val('tg_bat_dau'), 'Thời gian bắt đầu'); add(val('tg_ket_thuc'), 'Thời gian kết thúc');
    add(proj.du_an, 'Dự án', 'Tên dự án', 'Công trình', 'Tên công trình');
    add(proj.dia_diem, 'Địa điểm xây dựng', 'Địa điểm');
    add(proj.goi_thau, 'Gói thầu', 'Tên gói thầu');
    add(proj.hang_muc, 'Hạng mục', 'Hạng mục công trình');
    add(proj.chu_dau_tu, 'Chủ đầu tư');
    add(proj.tvqlda, 'Tư vấn quản lý dự án', 'Tư vấn QLDA');
    add(proj.tvgs, 'Tư vấn giám sát', 'Đơn vị tư vấn giám sát', 'Kính gửi');
    add(proj.tvtk, 'Tư vấn thiết kế', 'Đơn vị thiết kế');
    add(proj.nttc, 'Nhà thầu thi công', 'Đơn vị thi công', 'Nhà thầu');
    add(proj.don_vi_thi_nghiem, 'Đơn vị thí nghiệm');
    add(number, 'Số');
    const seen = new Set();
    return map.filter(([n]) => !seen.has(n.toLowerCase()) && seen.add(n.toLowerCase())).sort((a, b) => b[0].length - a[0].length)
      .map(([n, v]) => ({ re: new RegExp(`^\\s*(?:(?:[-–+•*]|\\d+[.)]|[a-zđ][.)])\\s*)?(?:đại\\s+diện\\s+)?${rx(n)}\\s*:`, 'i'), cell: new RegExp(`^\\s*${rx(n)}\\s*:?\\s*$`, 'i'), name: n, v }));
  }

  // ---------- chữ tự điền hiển thị màu đỏ: đánh dấu khi điền, tách run và tô màu sau cùng ----------
  const ON = '\uE000', OFF = '\uE001', MARKS = /[\uE000\uE001]/g;
  const mark = (v) => (/[^\s….·_]/.test(v) ? ON + v + OFF : v);
  const AFTER_COLOR = ['spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'shd', 'vertAlign', 'lang'];
  function redden(r) {
    const d = r.ownerDocument;
    let pr = kids(r, 'rPr')[0];
    if (!pr) r.prepend(pr = d.createElementNS(W, 'w:rPr'));
    kids(pr, 'color').forEach((x) => x.remove());
    const c = d.createElementNS(W, 'w:color'); c.setAttributeNS(W, 'w:val', 'FF0000');
    pr.insertBefore(c, [...pr.children].find((x) => AFTER_COLOR.includes(x.localName)) || null);
  }
  function colorize(body) {
    for (const p of all(body, 'p')) {
      let red = false;
      for (const r of all(p, 'r')) {
        if (!red && !all(r, 't').some((t) => t.textContent.includes(ON))) continue;
        const pr = kids(r, 'rPr')[0], parts = [];
        const push = (node) => { const last = parts[parts.length - 1]; if (last && last.red === red) last.nodes.push(node); else parts.push({ red, nodes: [node] }); };
        for (const c of [...r.children]) {
          if (c === pr) continue;
          if (c.localName !== 't') { push(c); continue; }
          for (const s of c.textContent.split(/([\uE000\uE001])/)) {
            if (s === ON) red = true;
            else if (s === OFF) red = false;
            else if (s) { const t = c.cloneNode(false); setT(t, s); push(t); }
          }
        }
        for (const part of parts) {
          const run = r.cloneNode(false);
          if (pr) run.append(pr.cloneNode(true));
          run.append(...part.nodes);
          if (part.red) redden(run);
          r.before(run);
        }
        r.remove();
      }
    }
    all(body, 't').forEach((t) => { if (MARKS.test(t.textContent)) t.textContent = t.textContent.replace(MARKS, ''); });
  }

  // ---------- tên người ký (đã tick "Ký" ở sheet Thông tin) dưới tiêu đề ô ký ----------
  const SIGN_RE = [['tvgs', /GIÁM SÁT|TVGS/], ['kt', /KỸ THUẬT.*(THI CÔNG|TRỰC TIẾP)|(CÁN BỘ|PHỤ TRÁCH) KỸ THUẬT$|^NGƯỜI (LẬP|GHI)( NHẬT KÝ)?$/], ['cht', /CHỈ HUY TRƯỞNG|(NHÀ THẦU|ĐƠN VỊ)( THI CÔNG)?$/],
    ['tvqlda', /QUẢN LÝ DỰ ÁN/], ['tvtk', /THIẾT KẾ$/], ['tn', /THÍ NGHIỆM$/], ['cdt', /CHỦ ĐẦU TƯ$/]];
  function signerOf(proj, role, hasCht) {
    const party = role === 'kt' || role === 'cht' ? 'nttc' : role;
    const named = (proj.nhan_su || []).filter((x) => x.party === party && x.ho_ten), list = named.some((x) => x.ky) ? named.filter((x) => x.ky) : named;   // chưa tick "Ký" cho ai thì lấy theo tên đã khai
    if (party !== 'nttc') return list[0];
    const title = (x) => String(x.chuc_vu || '').normalize('NFC');   // chức vụ gõ tổ hợp dấu vẫn nhận ra
    const cht = (x) => /chỉ huy|CHT/i.test(title(x)), kt = (x) => /kỹ thuật/i.test(title(x));
    if (role === 'cht') return list.find(cht) || list.find((x) => !kt(x));
    // cạnh đó không có ô Chỉ huy trưởng: ô kỹ thuật là ô ký duy nhất của nhà thầu nên không được bỏ trống
    return list.find(kt) || list.filter((x) => !cht(x)).pop() || (hasCht ? undefined : list[0]);
  }
  function headingRole(ps, anyCase) {   // anyCase: ô có dòng "(Ký, ghi rõ họ tên)" thì chắc là ô ký, không cần chữ hoa
    let s = ps.map((p) => textOf(p).trim()).filter((x) => x && !/^\(.*\)$/.test(x)).join(' ').replace(/\s+/g, ' ').normalize('NFC');
    if (anyCase) s = s.toLocaleUpperCase('vi');
    if (!s || s.length > 90 || /[:\d]/.test(s) || s !== s.toLocaleUpperCase('vi')) return '';
    const hit = SIGN_RE.find(([, re]) => re.test(s));
    return hit ? hit[0] : '';
  }
  // chừa khoảng trống để ký rồi ghi tên vào dòng cuối
  function writeName(ps, style, name) {
    let at = ps.length - 1;
    while (at >= 0 && !textOf(ps[at]).trim()) at--;
    const blanks = ps.slice(at + 1);
    let last = ps[ps.length - 1];
    for (let n = blanks.length; n < 4; n++) {
      const p = style.cloneNode(false), pr = kids(style, 'pPr')[0];
      if (pr) { const c = pr.cloneNode(true); kids(c, 'sectPr').forEach((x) => x.remove()); p.append(c); }
      last.after(p); last = p;
    }
    const run = all(style, 'r').find((r) => all(r, 't').length), rPr = run && kids(run, 'rPr')[0];
    addRun(last, mark(name), null);
    if (rPr) kids(last, 'r').pop().prepend(rPr.cloneNode(true));
  }
  // Dòng nhắc cách điền trong mẫu tải lên: "(Ký, ghi rõ họ tên)", "(Ký tên, đóng dấu)", "(Ghi rõ họ tên)", "(ghi tên công trình)"…
  const NOTE = /\(\s*(?:ký(?!\s*hiệu)|đóng dấu|họ (?:và )?tên|ghi (?:rõ(?!\s*\))|họ|tên|cụ thể|đầy đủ|chức)|nêu (?:rõ|tên|cụ thể)|điền )[^(){}]{0,160}\)|^\s*ký(?: tên)?,?\s*(?:và )?(?:ghi rõ|đóng dấu)[^{}:]{0,60}$/iu, SIGN_NOTE = /ký(?!\s*hiệu)|họ (và )?tên|đóng dấu/iu;
  // Xóa các dòng nhắc; ở ô ký thì đặt sẵn mã {ky_…} để tên người ký tự vào đúng chỗ
  function dropNotes(body) {
    let n = 0;
    for (const p of all(body, 'p')) {
      const cell = p.parentNode && p.parentNode.localName === 'tc' ? p.parentNode : null, next = p.nextElementSibling;
      let s = textOf(p).normalize('NFC');
      if (/^\s*\(\s*(ký(?!\s*hiệu)|ghi rõ)[^)]*$/iu.test(s) && next && next.localName === 'p' && /^[^(]{0,60}\)\s*$/.test(textOf(next))) { setAll(next, ''); setAll(p, (s = '(Ký)')); }   // dòng nhắc gõ thành 2 đoạn
      else if (s !== textOf(p)) all(p, 't').forEach((t) => { t.textContent = t.textContent.normalize('NFC'); });
      const m = NOTE.exec(textOf(p)); if (!m) continue;
      splice(p, m.index, m.index + m[0].length, ''); n++;
      if (!SIGN_NOTE.test(m[0])) continue;
      // tiêu đề ô ký: chữ phía trên trong cùng ô, hoặc ô ngay trên, hoặc đoạn liền trước (ngoài bảng)
      let ps = cell ? kids(cell, 'p') : [], at = ps.indexOf(p), heads = ps.slice(0, at + 1).filter((x) => textOf(x).trim()), after = ps.slice(at + 1), tr = cell && cell.parentNode;
      const col = tr ? kids(tr, 'tc').indexOf(cell) : -1, up = tr && tr.previousElementSibling, down = tr && tr.nextElementSibling, cellOf = (row) => row && row.localName === 'tr' && kids(row, 'tc')[col];
      if (cell && !heads.length && cellOf(up)) heads = kids(cellOf(up), 'p').filter((x) => textOf(x).trim());
      if (!cell) { let q = p; heads = textOf(p).trim() ? [p] : []; while (!heads.length && (q = q.previousElementSibling) && q.localName === 'p') if (textOf(q).trim()) heads = [q]; ps = [p]; for (q = p.nextElementSibling; q && q.localName === 'p' && !textOf(q).trim() && ps.length < 9; q = q.nextElementSibling) ps.push(q); after = ps.slice(1); at = 0; }
      const role = heads.length && headingRole(heads, true), below = cellOf(down);
      if (!role || after.some((x) => textOf(x).trim()) || (below && all(below, 'p').some((x) => textOf(x).trim()))) continue;   // mẫu đã có sẵn tên hoặc mã ở dưới
      if (!cell && all(p, 'tab').length) continue;   // nhiều người ký trên một dòng, cách nhau bằng Tab
      writeName(ps, heads[heads.length - 1], `{ky_${role}}`);
    }
    all(body, 't').forEach((t) => { if (MARKS.test(t.textContent)) t.textContent = t.textContent.replace(MARKS, ''); });
    return n;
  }
  function fillSigners(body, proj, used, chtBoxes) {   // used: ô ký đã đặt bằng trường {ky_…} thì không tự ghi tên nữa
    const slots = [];   // gom đủ các ô ký rồi mới ghi tên (cần biết biểu mẫu có ô Chỉ huy trưởng hay không)
    const put = (role, ps, style, box) => { if (role) slots.push({ role, ps, style, box }); };   // box: bảng ký chứa ô
    for (const tbl of all(body, 'tbl')) {
      if (/CỘNG\s*H(ÒA|OÀ)/i.test(all(tbl, 'p').map(textOf).join(' ').normalize('NFC'))) continue;   // bảng tiêu đề, không phải bảng ký
      const rows = kids(tbl, 'tr');
      rows.forEach((tr, i) => kids(tr, 'tc').forEach((tc, j) => {
        const ps = kids(tc, 'p'), heads = ps.filter((p) => textOf(p).trim()), role = headingRole(ps);
        if (!role) return;
        const below = rows[i + 1] && kids(rows[i + 1], 'tc')[j];
        const space = below && !all(below, 'p').some((p) => textOf(p).trim()) ? kids(below, 'p') : null;
        put(role, space && space.length ? space : ps, heads[heads.length - 1], tbl);
      }));
    }
    // tiêu đề ký đặt ngoài bảng
    const list = kids(body, 'p');
    for (let i = 0; i < list.length; i++) {
      if (!headingRole([list[i]])) continue;
      const heads = [list[i]];
      while (list[i + 1] && textOf(list[i + 1]).trim() && headingRole([...heads, list[i + 1]])) heads.push(list[++i]);
      const blanks = [];
      while (list[i + 1] && !textOf(list[i + 1]).trim()) blanks.push(list[++i]);
      if (list[i + 1] && blanks.length < 2) continue;
      put(headingRole(heads), [...heads, ...blanks], heads[heads.length - 1]);
    }
    let count = 0;
    for (const { role, ps, style, box } of slots) {
      if (used.has(role)) continue;
      const hasCht = chtBoxes.has(box) || slots.some((s) => s.role === 'cht' && s.box === box);   // chỉ xét trong cùng bảng ký
      const x = signerOf(proj, role, hasCht);
      if (x) { writeName(ps, style, x.ho_ten); count++; }
    }
    return count;
  }

  // ---------- điền một thân văn bản; trả về số vị trí đã điền ----------
  // ---------- mẫu "thấy mã nào điền mã đó" ----------
  const FLAG = '_qlclCodes';   // bookmark ẩn đánh dấu mẫu đã chuyển: không tự điền nữa (Word lưu lại vẫn còn)
  const PARTIES = ['cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn'];
  const REPEAT = /\{\s*(cdt|tvqlda|tvtk|tvgs|nttc|tn)_(ten|chuc_vu)\s*\}/;
  const flagged = (body) => all(body, 'bookmarkStart').some((b) => b.getAttributeNS(W, 'name') === FLAG);
  // dòng có {tvgs_ten}…: nhân theo số người; các dòng liền kề cùng mã được gộp làm một
  function repeatRows(body, data, proj) {
    const groups = [];
    for (const p of all(body, 'p')) {
      const m = REPEAT.exec(textOf(p));
      if (!m) continue;
      let unit = p;
      for (let e = p.parentNode; e && e !== body; e = e.parentNode) if (e.localName === 'tr') { unit = e; break; }
      const last = groups[groups.length - 1];
      if (last && last.units.includes(unit)) continue;
      if (last && last.party === m[1] && last.units[last.units.length - 1].nextElementSibling === unit) last.units.push(unit);
      else groups.push({ party: m[1], units: [unit] });
    }
    for (const { party, units } of groups) {
      let list = ((data.parties || {})[party] || []).filter((x) => x.ho_ten || x.chuc_vu);
      if (!list.length) list = (proj.nhan_su || []).filter((x) => x.party === party && (x.ho_ten || x.chuc_vu));
      const tpl = units[0], last = units[units.length - 1];
      const copies = (list.length ? list : [{}]).map((x) => {
        const copy = tpl.cloneNode(true);
        for (const p of copy.localName === 'p' ? [copy] : all(copy, 'p'))
          for (const m of [...textOf(p).matchAll(new RegExp(REPEAT, 'g'))].reverse()) splice(p, m.index, m.index + m[0].length, mark((m[2] === 'ten' ? x.ho_ten : x.chuc_vu) || '……………'));
        return copy;
      });
      last.after(...copies); units.forEach((u) => u.remove());
    }
  }
  // chạy đúng logic tự điền nhưng ghi {mã} thay cho giá trị
  // chỉ {tên_trường_hợp_lệ} mới là mã; sheets.js bổ sung tên các trường vào KNOWN
  const KNOWN = new Set(['so', 'so_pyc', 'du_an', 'dia_diem', 'goi_thau', 'hang_muc', 'tinh_thanh', 'chu_dau_tu', 'tvqlda', 'tvgs', 'tvtk', 'nttc', 'don_vi_thi_nghiem']);
  const isCode = (k) => KNOWN.has(k) || /^(ky_(cdt|tvgs|cht|kt|tvtk|tvqlda|tn)|(cdt|tvqlda|tvtk|tvgs|nttc|tn)_(ten|chuc_vu)|(tg_bat_dau|tg_ket_thuc|ngay_lap)(_(gio|phut|ngay|thang|nam))?)$/.test(k);
  // mẫu cũ {{mã}} -> {mã}
  function shorten(body) {
    let n = 0;
    for (const p of all(body, 'p')) for (const m of [...textOf(p).matchAll(/\{\{\s*(\w+)\s*\}\}/g)].reverse())
      if (isCode(m[1])) { splice(p, m.index, m.index + m[0].length, `{${m[1]}}`); n++; }
    return n;
  }
  // dòng "Ông: … Chức vụ: …" -> bảng 4 cột không viền để thẳng hàng dọc
  const LINE = /^\s*((?:[-–+•*]\s*)?(?:Ông(?:\s*(?:\/\s*Bà|\(\s*Bà\s*\)))?|Bà)\s*:)([\s\S]*?)(Chức\s*vụ\s*:)([\s\S]*)$/iu;
  // cột "+ Ông (Bà):" cần rộng hơn "+ Ông:" để không xuống dòng (kể cả bảng đã tạo trước đó)
  function widen(tbl) {
    const cols = all(tbl, 'gridCol'), size = (i) => Number(cols[i].getAttributeNS(W, 'w'));
    if (cols.length !== 4 || size(0) !== 1134) return 0;
    const set = (i, w) => { cols[i].setAttributeNS(W, 'w:w', w); kids(tbl, 'tr').forEach((tr) => all(kids(tr, 'tc')[i], 'tcW')[0]?.setAttributeNS(W, 'w:w', w)); };
    set(1, size(1) - (1814 - 1134)); set(0, 1814);
    return 1;
  }
  function tabulate(body) {
    const d = body.ownerDocument;
    const el = (tag, attrs, ...children) => { const x = d.createElementNS(W, 'w:' + tag); for (const k in attrs) x.setAttributeNS(W, 'w:' + k, attrs[k]); x.append(...children); return x; };
    const match = (p) => p.localName === 'p' && !all(p, 'br').length && !all(p, 'sectPr').length && !all(p, 'drawing').length && LINE.exec(textOf(p).normalize('NFC'));
    const groups = [];
    for (const p of kids(body, 'p')) {
      const m = match(p);
      if (!m) continue;
      const last = groups[groups.length - 1];
      if (last && last[last.length - 1].p.nextElementSibling === p) last.push({ p, m });
      else groups.push([{ p, m }]);
    }
    for (const g of groups) {
      const coded = g.some((x) => /\{\w+\}/.test(x.m[0]));   // đã có mã thì dòng chỉ toàn dấu chấm là dòng thừa
      const lines = coded ? g.filter((x) => !(DOTS.test(x.m[2]) && DOTS.test(x.m[4]))) : g;
      const ind = all(g[0].p, 'ind')[0], num = (n) => Number((ind && (ind.getAttributeNS(W, n) || '')) || 0);
      const left = Math.max(0, Math.min(2000, (num('left') || num('start')) + num('firstLine') - num('hanging')));
      const widths = [1134, 3402 - Math.min(left, 1100), 1247, 3288 - Math.max(0, left - 1100)];
      const tbl = el('tbl', {},
        el('tblPr', {}, el('tblW', { w: widths.reduce((a, b) => a + b), type: 'dxa' }), el('tblInd', { w: left, type: 'dxa' }),
          el('tblBorders', {}, ...['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((n) => el(n, { val: 'nil' }))),
          el('tblLayout', { type: 'fixed' }), el('tblCellMar', {}, el('left', { w: 0, type: 'dxa' }), el('right', { w: 57, type: 'dxa' }))),
        el('tblGrid', {}, ...widths.map((w) => el('gridCol', { w }))));
      for (const { p, m } of lines) {
        const run = all(p, 'r').find((r) => all(r, 't').length), rPr = run && kids(run, 'rPr')[0];
        tbl.append(el('tr', {}, ...[m[1], m[2], m[3], m[4]].map((text, i) => {
          const para = el('p', {}), pPr = kids(p, 'pPr')[0];
          if (pPr) { const c = pPr.cloneNode(true); for (const n of ['ind', 'tabs', 'jc', ...(i ? ['numPr'] : [])]) kids(c, n).forEach((x) => x.remove()); para.append(c); }
          const t = el('t', {}); setT(t, text.trim() || '……………');
          para.append(el('r', {}, ...(rPr ? [rPr.cloneNode(true)] : []), t));
          return el('tc', {}, el('tcPr', {}, el('tcW', { w: widths[i], type: 'dxa' })), para);
        })));
      }
      if (lines.some((x) => /Bà/i.test(x.m[1]))) widen(tbl);
      g[0].p.before(tbl);
      g.forEach((x) => x.p.remove());
    }
    let fixed = 0;
    for (const t of kids(body, 'tbl')) if (/^\s*[-+•*–]?\s*(Ông\s*[\/(]\s*Bà|Bà)/.test(all(t, 'p').length ? textOf(all(t, 'p')[0]) : '')) fixed += widen(t);
    return groups.length + fixed;
  }
  function toCodes(body, fields) {
    if (flagged(body)) return 0;
    const labels = new Map(fields.flatMap(([, list]) => list)), f = {}, proj = {};
    for (const k of labels.keys()) if (!/^ky_|^(cdt|tvqlda|tvtk|tvgs|nttc|tn)_(ten|chuc_vu)$|^(tg_bat_dau|tg_ket_thuc|ngay_lap)_/.test(k)) f[k] = `{${k}}`;
    ['du_an', 'dia_diem', 'goi_thau', 'hang_muc', 'chu_dau_tu', 'tvqlda', 'tvgs', 'tvtk', 'nttc', 'don_vi_thi_nghiem'].forEach((k) => (proj[k] = `{${k}}`));
    const sign = (role, party, chuc_vu) => ({ party, chuc_vu, ky: true, ho_ten: `{ky_${role}}` });
    proj.nhan_su = [...['cdt', 'tvqlda', 'tvtk', 'tvgs', 'tn'].map((p) => sign(p, p, '')), sign('cht', 'nttc', 'chỉ huy'), sign('kt', 'nttc', 'kỹ thuật')];
    const parties = {}; PARTIES.forEach((p) => (parties[p] = [{ ho_ten: `{${p}_ten}`, chuc_vu: `{${p}_chuc_vu}` }]));
    const R = { fieldType: () => 'text', fieldLabel: (k) => labels.get(k) || k, fmtDate: (v) => v, fmtDT: (v) => v, stt: () => false };
    const count = fillBody(body, R, { f, parties }, proj, '{so}', true);
    const flag = body.ownerDocument.createElementNS(W, 'w:bookmarkStart'), end = body.ownerDocument.createElementNS(W, 'w:bookmarkEnd');
    flag.setAttributeNS(W, 'w:id', '9999'); flag.setAttributeNS(W, 'w:name', FLAG); end.setAttributeNS(W, 'w:id', '9999');
    body.prepend(flag, end);
    return count;
  }

  // Nhật ký: mỗi loại nhân công, máy một dòng bảng, tên ở cột đầu, số lượng ở cột hai: "Máy đào một gầu, bánh xích | 1 máy"
  const RESOURCE = [[/^(công nhân|nhân công|nhân lực)/i, 'nhan_cong'], [/^(thiết bị|máy)/i, 'may_thi_cong']];
  function splitResource(tr, value, done) {
    const only = (c, text, base) => { const list = kids(c, 'p'), p = base || list.find((x) => textOf(x).trim()) || list[0]; list.forEach((x) => { if (x !== p) x.remove(); }); if (text != null) setAll(p, text); done.add(p); return p; };
    const code = (p) => /\{\s*(nhan_cong|may_thi_cong)\s*\}/.test(textOf(p)), tcs = kids(tr, 'tc'), row = tr.cloneNode(true);
    const items = String(value).split('; ').map((x) => { const i = x.lastIndexOf(': '); return i < 0 ? [x, ''] : [x.slice(0, i), x.slice(i + 2)]; });
    const fill = (next, name, qty) => {
      const cs = kids(next, 'tc'), own = kids(cs[0], 'p'), text = own.filter((p) => textOf(p).trim());
      only(cs[0], mark(name), own.find(code) || text.find((p) => DOTS.test(textOf(p))) || text[0]);
      const q = only(cs[1], mark(qty)), pr = kids(q, 'pPr')[0]; if (pr) kids(pr, 'ind').forEach((x) => x.remove());   // mã đặt trong đoạn thụt dòng: số lượng vẫn nằm giữa ô
      cs.slice(2).forEach((c) => only(c));
      return next;
    };
    const title = kids(tcs[0], 'p').find((p) => textOf(p).trim() && !DOTS.test(textOf(p)) && !code(p));
    if (title) { only(tcs[0], null, title); tcs.slice(1).forEach((c) => only(c, '')); }
    let last = tr;
    items.forEach(([name, qty]) => { const next = fill(row.cloneNode(true), name, qty); last.after(next); last = next; });
    if (!title) tr.remove();
  }
  function fillBody(body, R, data, proj, number, coding) {
    let count = 0;
    const manual = !coding && flagged(body);
    const labels = labelsOf(R, data, proj, number), f = data.f || {};
    const done = new Set(), used = new Set();
    all(body, 't').forEach((t) => { t.textContent = t.textContent.normalize('NFC'); });

    shorten(body); dropNotes(body);
    tabulate(body);
    if (!coding) repeatRows(body, data, proj);
    // bảng nhân lực, máy đã chèn mã {nhan_cong}, {may_thi_cong}: tách tên và số lượng ra hai cột
    if (!coding) for (const [, k] of RESOURCE) for (const tr of f[k] ? all(body, 'tr') : []) {
      const tcs = kids(tr, 'tc'); if (tcs.length < 2 || all(tr, 'tbl').length) continue;
      const own = [...kids(tcs[0], 'p'), ...kids(tcs[1], 'p')].find((p) => textOf(p).replace(/^[\s\-–+•*]+/, '').trim() === `{${k}}`);
      const head = kids(tr.parentNode, 'tr')[0]; if (!own || (tcs.length === 2 && !/số lượng/i.test(all(head, 'p').map(textOf).join(' ')))) continue;
      splitResource(tr, f[k], done); count++;
    }
    // 1) mã {khóa} (tùy chọn)
    // chỉ coi là "đã có ô Chỉ huy trưởng" khi {ky_cht} nằm cùng bảng ký, không xét cả file (file gộp PYC + BBNT)
    const tableOf = (p) => { for (let e = p.parentNode; e && e !== body; e = e.parentNode) if (e.localName === 'tbl') return e; return null; };
    const chtBoxes = new Set(all(body, 'p').filter((p) => /\{\s*ky_cht\s*\}/.test(textOf(p))).map(tableOf).filter(Boolean));
    for (const p of all(body, 'p')) {
      const found = [...textOf(p).matchAll(/\{\s*(\w+)\s*\}/g)].reverse();
      for (const m of found) {
        if (!isCode(m[1]) && !(m[1] in f) && !(m[1] in (data.m || {}))) continue;   // {chữ khác} giữ nguyên
        const k = m[1], sign = /^ky_(cdt|tvgs|cht|kt|tvtk|tvqlda|tn)$/.exec(k);
        if (sign) used.add(sign[1]);
        if (coding) { done.add(p); continue; }
        const raw = sign ? (signerOf(proj, sign[1], chtBoxes.has(tableOf(p))) || {}).ho_ten : f[k] != null && f[k] !== '' ? f[k] : (data.m || {})[k] || proj[k];   // data.m: cột của dòng đang trộn
        const part = /^(tg_bat_dau|tg_ket_thuc|ngay_lap)_(gio|phut|ngay|thang|nam)$/.exec(k);
        if (part) {
          const d = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d))?/.exec(f[part[1]] || '') || [];
          splice(p, m.index, m.index + m[0].length, mark(d[{ nam: 1, thang: 2, ngay: 3, gio: 4, phut: 5 }[part[2]]] || '….'));
          count++; done.add(p); continue;
        }
        const tail = textOf(p).slice(m.index + m[0].length).startsWith('/');   // mẫu đã có đuôi /CV, /PYC
        const stem = (x) => (tail ? String(x).split('/')[0] : x);
        const cell = p.parentNode.localName === 'tc' && ['nhan_cong', 'may_thi_cong', 'vat_lieu'].includes(k) && textOf(p).trim() === m[0] ? String(raw || '').split('; ') : [];
        if (cell.length > 1) {   // nhật ký: mã đứng riêng trong ô bảng thì mỗi loại một dòng
          cell.reduce((last, x) => { const q = p.cloneNode(true); setAll(q, mark(x)); last.after(q); done.add(q); return q; }, p);
          p.remove(); count++; continue;
        }
        const v = k === 'so' ? stem(number) : k === 'so_pyc' ? stem(raw || number) : /^\d{4}-\d\d-\d\d$/.test(raw) ? R.fmtDate(raw) : /^\d{4}-\d\d-\d\dT/.test(raw) ? R.fmtDT(raw) : raw;
        splice(p, m.index, m.index + m[0].length, typeof v === 'string' || typeof v === 'number' ? mark(String(v)) : '');
        count++; done.add(p);
      }
    }

    // 2) thành phần tham gia: dòng "Ông (Bà): … Chức vụ: …" (đoạn văn hoặc dòng bảng)
    const people = (role) => {
      let list = ((data.parties || {})[role] || []).filter((x) => x.ho_ten || x.chuc_vu);
      if (!list.length) list = (proj.nhan_su || []).filter((x) => x.party === role && (x.ho_ten || x.chuc_vu));
      return list;
    };
    const PERSON = /(?<!\p{L})(Ông\s*(\/\s*Bà|\(\s*Bà\s*\))?|Bà)\s*:/iu, ROLE = /Chức\s*vụ\s*:/i;
    const rowOf = (p) => { for (let e = p.parentNode; e && e !== body; e = e.parentNode) if (e.localName === 'tr') return e; return null; };
    const groups = [];
    let party = '', group = null;
    for (const p of manual ? [] : all(body, 'p')) {
      const s = textOf(p), row = rowOf(p), unit = row || p;
      if (PERSON.test(s)) {
        if (!group || group.party !== party) groups.push((group = { party, units: [] }));
        if (!group.units.includes(unit)) group.units.push(unit);
      } else if (!row && s.trim() && s.length < 160 && !/^\s*Căn cứ/i.test(s)) {
        const hit = PARTY_RE.find(([, re]) => re.test(s));
        if (hit) { party = hit[0]; group = null; }
      }
    }
    const fillPerson = (unit, x) => {
      const ps = unit.localName === 'p' ? [unit] : all(unit, 'p');
      const put = (re, value, until) => {
        const i = ps.findIndex((p) => re.test(textOf(p)));
        if (i < 0) return;
        const s = textOf(ps[i]), m = re.exec(s), label = m.index + m[0].length;
        const lead = /^\s*(?=[….·_])/.exec(s.slice(label));   // giữ Tab đứng trước dãy chấm
        const from = label + (lead ? lead[0].length : 0), rest = s.slice(from);
        const stop = until ? rest.search(until) : -1;
        const end = stop < 0 ? s.length : from + stop;
        if (unit.localName === 'tr' && DOTS.test(s.slice(from, end)) && ps[i + 1] && !PERSON.test(textOf(ps[i + 1])) && !ROLE.test(textOf(ps[i + 1]))) { setAll(ps[i + 1], mark(value)); done.add(ps[i + 1]); }
        else splice(ps[i], from, end, ' ' + mark(value) + (stop < 0 ? '' : '    '));
        done.add(ps[i]); count++;
      };
      put(PERSON, x.ho_ten || '……………………', /\t|Chức\s*vụ/i);
      put(ROLE, x.chuc_vu || '……………', /\t/);
    };
    for (const g of groups) {
      const list = g.party ? people(g.party) : [];
      if (!list.length || g.units.some((u) => /\{/.test((u.localName === 'p' ? [u] : all(u, 'p')).map(textOf).join()))) continue;
      if (coding) g.units.splice(1).forEach((u) => u.remove());   // chỉ giữ một dòng lặp
      while (g.units.length < list.length) { const last = g.units[g.units.length - 1], copy = last.cloneNode(true); last.after(copy); g.units.push(copy); }
      g.units.forEach((u, i) => fillPerson(u, list[i] || { ho_ten: '', chuc_vu: '' }));
    }

    // 3) bảng dữ liệu (danh mục vật liệu, mẫu…): khớp theo tiêu đề cột
    const key = (s) => s.toLowerCase().replace(/[^\p{L}\p{N}]/gu, '');
    const cellText = (c) => all(c, 'p').map(textOf).join(' ');
    for (const tbl of all(body, 'tbl')) {
      const rows = kids(tbl, 'tr');
      for (const [id, values] of Object.entries(data.t || {})) {
        const cols = (data.cols || {})[id], filled = (values || []).filter((r) => r.some((c, i) => c && !(cols && R.stt(cols[i]))));
        if (!cols || !filled.length || !rows.length) continue;
        const head = kids(rows[0], 'tc').map((c) => key(cellText(c)));
        const at = cols.map((c) => head.indexOf(key(c)));
        if (at.filter((i) => i >= 0).length < 2) continue;
        if (rows.length < 2) {   // mẫu chỉ có dòng tiêu đề: thêm một dòng dữ liệu, chữ thường
          const tr = rows[0].cloneNode(true); all(tr, 'p').forEach((p) => setAll(p, '')); ['b', 'bCs', 'tblHeader'].forEach((x) => all(tr, x).forEach((y) => y.remove()));
          rows[0].after(tr); rows.push(tr);
        }
        let last = rows[1];
        filled.forEach((r, n) => {
          let tr = kids(tbl, 'tr')[n + 1];
          if (!tr) { tr = last.cloneNode(true); last.after(tr); }
          last = tr;
          const cells = kids(tr, 'tc');
          at.forEach((i, c) => { if (i < 0 || !cells[i]) return; const ps = all(cells[i], 'p'); setAll(ps[0], mark(String(r[c] || ''))); ps.slice(1).forEach((p) => setAll(p, '')); ps.forEach((p) => done.add(p)); });
          count++;
        });
        break;
      }
    }

    if (manual) { colorize(body); return count; }
    // 4) "- Bắt đầu:   giờ   , ngày ….. tháng ….. năm 2026" (và Kết thúc)
    for (const [re, value] of [[/bắt\s*đầu(?:\s*nghiệm\s*thu)?\s*:/i, f.tg_bat_dau], [/kết\s*thúc(?:\s*nghiệm\s*thu)?\s*:/i, f.tg_ket_thuc]]) {
      const key = re.source.startsWith('bắt') ? 'tg_bat_dau' : 'tg_ket_thuc';
      const v = coding ? [0, ...['nam', 'thang', 'ngay', 'gio', 'phut'].map((x) => `{${key}_${x}}`)] : /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)/.exec(value || '');
      if (!v) continue;
      for (const p of all(body, 'p')) {
        const s = textOf(p), head = re.exec(s);
        if (done.has(p) || !head || !/giờ[\s\S]*ngày[\s\S]*tháng[\s\S]*năm/i.test(s)) continue;
        const from = head.index + head[0].length;
        const m = /^(\s*)([\d….]*\s*)(giờ)([\s\d….]*?)(\s*,?\s*ngày)([\s\d….]*)(tháng)([\s\d….]*)(năm)([\s\d….]*)/i.exec(s.slice(from));
        if (!m) continue;
        const spans = [];
        let pos = from;
        m.slice(1).forEach((part) => { spans.push([pos, pos + part.length]); pos += part.length; });
        const put = (i, text, tail = '') => splice(p, spans[i][0], spans[i][1], text.replace(/\S+/, mark) + tail);
        put(9, ' ' + v[1]); put(7, ` ${v[2]} `); put(5, ` ${v[3]} `); put(3, ' ' + v[5]); put(1, v[4], ' ');   // thay từ phải sang trái
        done.add(p); count++;
      }
    }

    // 4b) số biên bản / số phiếu nằm giữa dòng: "BIÊN BẢN SỐ: ……/CV", "Phiếu yêu cầu nghiệm thu số: …../PYC"
    for (const p of all(body, 'p')) {
      if (done.has(p)) continue;
      const found = [...textOf(p).matchAll(/(số\s*:?)([\s….·_]*\d*[\s….·_]*)\/\s*(CV|PYC)(?![\p{L}\d])/giu)].reverse();
      for (const m of found) {
        const pyc = m[3].toUpperCase() === 'PYC';
        const stem = coding ? (pyc ? '{so_pyc}' : '{so}') : String((pyc && f.so_pyc) || number || '').split('/')[0];
        if (!stem) continue;
        const from = m.index + m[1].length;
        splice(p, from, from + m[2].length, ' ' + mark(stem));
        done.add(p); count++;
      }
    }

    // 4c) nhật ký: bảng "Công nhân / Thiết bị máy móc | Số lượng | Tình trạng"
    for (const [re, k] of RESOURCE) {
      if (!f[k]) continue;
      for (const tr of all(body, 'tr')) {
        const tcs = kids(tr, 'tc'), ps = tcs.length > 2 ? kids(tcs[0], 'p') : [], title = ps.find((p) => textOf(p).trim());
        if (!title || done.has(title) || !re.test(textOf(title).trim()) || ps.some((p) => p !== title && !DOTS.test(textOf(p))) || !tcs.slice(1).every((c) => DOTS.test(cellText(c)))) continue;
        if (coding) { const [a, ...rest] = kids(tcs[1], 'p'); rest.forEach((x) => x.remove()); setAll(a, `{${k}}`); done.add(a); done.add(title); }
        else splitResource(tr, f[k], done);
        count++; break;
      }
    }

    // 5) "Nhãn: giá trị" trong đoạn văn, hoặc ô nhãn + ô trống bên cạnh
    for (const p of all(body, 'p')) {
      if (done.has(p)) continue;
      const s = textOf(p);
      const cell = p.parentNode.localName === 'tc' ? p.parentNode : null, next = cell && cell.nextElementSibling;
      const beside = next && next.localName === 'tc' && DOTS.test(cellText(next)) ? all(next, 'p')[0] : null;
      const hit = labels.find((l) => l.re.test(s) || (beside && l.cell.test(s)));
      if (!hit) continue;
      const m = hit.re.exec(s);
      const below = p.nextElementSibling, dotted = m && DOTS.test(s.slice(m[0].length)) && below && below.localName === 'p' && /^(?=.*(…|\.{4}))[\s….·_]+$/.test(textOf(below));
      if (beside && (!m || DOTS.test(s.slice(m[0].length)))) { setAll(beside, mark(hit.v)); done.add(beside); }
      else if (dotted) { setAll(below, mark(hit.v)); done.add(below); }   // chỗ chấm nằm ở dòng dưới
      else {
        const from = m[0].length + /^ */.exec(s.slice(m[0].length))[0].length;   // chừa dấu cách sau nhãn để giá trị không ăn theo định dạng đậm
        const tab = s.indexOf('\t', from);
        const end = tab > 0 && !DOTS.test(s.slice(from, tab)) ? tab : s.length;
        let value = hit.v;
        if (hit.name === 'Số') {   // mẫu đã có đuôi (…../BBNT) thì chỉ thay phần số
          const tail = /^[\s….\d_]*\/\s*([^\s…]+)\s*$/.exec(s.slice(from, end));
          if (tail) value = value.split('/')[0] + '/' + tail[1];
        }
        splice(p, from, end, (from === m[0].length ? ' ' : '') + mark(value));
      }
      done.add(p); count++;
    }

    // 6) dòng ngày lập: "Đà Nẵng, ngày … tháng … năm …"
    const day = coding ? 'ngày {ngay_lap_ngay} tháng {ngay_lap_thang} năm {ngay_lap_nam}' : R.fmtDate(f.ngay_lap);
    if (day) {
      const DATE = /ngày[\s….\d_/]*tháng[\s….\d_/]*năm[\s….\d_]*$/i;
      for (const p of all(body, 'p')) {
        const s = textOf(p), m = DATE.exec(s);
        if (!m || done.has(p) || s.trim().length > 70 || /căn cứ|:/i.test(s)) continue;
        splice(p, m.index, s.length, mark(day));
        const place = /^(\s*)([^,]*),/.exec(s);
        if (place && (f.dia_diem_lap || proj.tinh_thanh)) splice(p, place[1].length, place[1].length + place[2].length, mark(f.dia_diem_lap || proj.tinh_thanh));
        count++;
        break;
      }
    }
    count += fillSigners(body, proj, used, chtBoxes);
    if (coding) all(body, 't').forEach((t) => { t.textContent = t.textContent.replace(MARKS, ''); });
    else colorize(body);
    return count;
  }

  // ---------- file docx ----------
  const parseXml = (bytes) => { const d = new DOMParser().parseFromString(dec.decode(bytes), 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('Không đọc được nội dung file Word.'); return d; };
  async function open(buf) {
    const files = await unzip(buf);
    if (!files.has('word/document.xml')) throw new Error('File không phải .docx hợp lệ.');
    return files;
  }
  // items: [{data, number}] -> một file .docx, mỗi biên bản bắt đầu ở trang mới
  async function fill(buf, R, proj, items) {
    const files = await open(buf), xml = parseXml(files.get('word/document.xml')), body = all(xml, 'body')[0];
    const sect = kids(body, 'sectPr')[0] || null;
    const original = [...body.children].filter((c) => c !== sect).map((c) => c.cloneNode(true));
    original.forEach((c) => c.remove());
    [...body.children].forEach((c) => { if (c !== sect) c.remove(); });
    let count = 0;
    items.forEach((it, i) => {
      const box = xml.createElementNS(W, 'w:body');
      original.forEach((c) => box.append(c.cloneNode(true)));
      count += fillBody(box, R, it.data, proj, it.number);
      if (i) {
        ['bookmarkStart', 'bookmarkEnd'].forEach((n) => all(box, n).forEach((x) => x.remove()));
        const p = xml.createElementNS(W, 'w:p'), r = xml.createElementNS(W, 'w:r'), br = xml.createElementNS(W, 'w:br');
        br.setAttributeNS(W, 'w:type', 'page'); r.append(br); p.append(r); body.insertBefore(p, sect);
      }
      [...box.children].forEach((c) => body.insertBefore(c, sect));
    });
    [...xml.getElementsByTagNameNS('*', 'docPr')].forEach((d, i) => d.setAttribute('id', String(i + 1)));
    files.set('word/document.xml', enc.encode(new XMLSerializer().serializeToString(xml)));
    return { blob: await zip(files), files, count };
  }

  // Cắt file mẫu, chỉ giữ các trang [from, to] (theo ngắt trang / ngắt trang Word đã ghi trong file)
  async function pages(buf, from, to) {
    const files = await open(buf), xml = parseXml(files.get('word/document.xml')), body = all(xml, 'body')[0];
    const hard = (b) => b.getAttributeNS(W, 'type') === 'page';
    let page = 1, dirty = false, total = 1;   // dirty: trang hiện tại đã có chữ (tránh đếm 2 lần cùng một chỗ ngắt)
    const units = [];
    for (const block of [...body.children]) {
      if (block.localName === 'sectPr') continue;
      if (block.localName.startsWith('bookmark')) continue;   // giữ dấu mẫu đã chuyển mã
      for (const unit of block.localName === 'tbl' ? kids(block, 'tr') : [block]) {
        let start = 0, end = 0, soft = false;
        const first = page;
        for (const e of unit.getElementsByTagNameNS(W, '*')) {
          const n = e.localName;
          if (n === 't' && e.textContent.trim()) { start = start || page; end = total = page; dirty = true; }
          else if (n === 'br' && hard(e)) { page++; dirty = false; }
          else if ((n === 'lastRenderedPageBreak' || n === 'pageBreakBefore') && !soft && dirty) { page++; dirty = false; soft = true; }   // mỗi dòng bảng chỉ tính 1 lần
        }
        units.push({ unit, block, start: start || first, end: end || first });
        const sect = all(unit, 'sectPr')[0], type = sect && kids(sect, 'type')[0];
        if (sect && dirty && !(type && type.getAttributeNS(W, 'val') === 'continuous')) { page++; dirty = false; }
      }
    }
    if (total <= 2) return buf;   // file chỉ gồm 2 trang nhật ký: dùng nguyên file
    if (total < to) throw new Error(`Chưa xuất nhật ký: file mẫu chỉ nhận ra ${total} trang. Hãy tải lên sheet Nhật ký TC file Word chỉ gồm 2 trang nhật ký (trang 6 và 7).`);
    for (const u of units) if (u.end < from || u.start > to) u.unit.remove();
    for (const t of kids(body, 'tbl')) if (!kids(t, 'tr').length) t.remove();
    // bỏ ngắt trang thừa ở đầu và cuối đoạn đã cắt (mỗi ngày tự sang trang mới)
    const blocks = [...body.children].filter((c) => c.localName !== 'sectPr');
    if (blocks.length) {
      const first = blocks[0], last = blocks[blocks.length - 1], start = all(first, 't')[0], end = all(last, 't').pop();
      const before = (x, y) => !!(x.compareDocumentPosition(y) & 4);
      all(first, 'br').filter((x) => hard(x) && (!start || before(x, start))).forEach((x) => x.remove());
      all(first, 'pageBreakBefore').forEach((x) => x.remove());
      all(last, 'br').filter((x) => hard(x) && (!end || before(end, x))).forEach((x) => x.remove());
    }
    files.set('word/document.xml', enc.encode(new XMLSerializer().serializeToString(xml)));
    return (await zip(files)).arrayBuffer();
  }

  const toB64 = (buf) => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000)); return btoa(s); };
  const fromB64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
  function download(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }
  // Dữ liệu mẫu có đủ mọi nhãn, dùng để đếm xem file tải lên nhận diện được bao nhiêu vị trí
  async function inspect(buf, R, tpl) {
    const f = {}; [...(tpl.fields || []), 'ngay_lap'].forEach((k) => (f[k] = ['date', 'dt'].includes(R.fieldType(k)) ? '2026-01-01T08:00' : 'x'));
    const proj = {}; ['du_an', 'dia_diem', 'goi_thau', 'hang_muc', 'tinh_thanh', 'chu_dau_tu', 'tvqlda', 'tvgs', 'tvtk', 'nttc', 'don_vi_thi_nghiem'].forEach((k) => (proj[k] = 'x'));
    proj.nhan_su = ['cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn'].map((party) => ({ party, ho_ten: 'x', chuc_vu: 'x' }));
    const t = {}, cols = {};
    (tpl.tables || []).forEach((tb) => { cols[tb.id] = tb.columns; t[tb.id] = [tb.columns.map(() => 'x')]; });
    return (await fill(buf, R, proj, [{ data: { f, t, cols }, number: '1' }])).count;
  }

  // ---------- xem & sửa chữ trực tiếp; định dạng, bảng, ảnh trong file được giữ nguyên ----------
  async function editor(buf, canEdit, onChange, fields) {
    const files = await open(buf), xml = parseXml(files.get('word/document.xml'));
    const attr = (e, n) => (e ? e.getAttributeNS(W, n) : null);
    const one = (e, n) => (e ? kids(e, n)[0] : null);
    const styles = new Map();
    let base = [null, null];
    if (files.has('word/styles.xml')) {
      const st = parseXml(files.get('word/styles.xml'));
      all(st, 'style').forEach((x) => styles.set(attr(x, 'styleId'), x));
      const dd = all(st, 'docDefaults')[0];
      if (dd) base = [all(dd, 'pPr')[0], all(dd, 'rPr')[0]];
    }
    const css = (el, pPr, rPr) => {
      const jc = attr(one(pPr, 'jc'), 'val'), sz = attr(one(rPr, 'sz'), 'val'), on = (n) => { const x = one(rPr, n); return x ? !['0', 'false', 'none'].includes(attr(x, 'val')) : null; };
      if (jc) el.style.textAlign = { both: 'justify', end: 'right', start: 'left' }[jc] || jc;
      if (sz) el.style.fontSize = sz / 2 + 'pt';
      if (on('b') != null) el.style.fontWeight = on('b') ? '700' : '400';
      if (on('i') != null) el.style.fontStyle = on('i') ? 'italic' : 'normal';
      if (on('u')) el.style.textDecoration = 'underline';
    };
    const pmap = new WeakMap();
    const make = (tag, cls) => { const e = document.createElement(tag); if (cls) e.className = cls; return e; };
    const plain = (s) => s.replace(/\u00a0/g, ' ');

    // thay [a, b) bằng text, chèn vào run đang có để không sinh run mới mỗi lần gõ
    function change(p, a, b, text) {
      const segs = segments(p);
      let host = segs.find((s) => s.edit && s.b > a && s.a < b) || segs.find((s) => s.edit && s.a < a && s.b >= a) || segs.find((s) => s.edit && s.a === a);
      segs.forEach((s) => {
        if (s === host) return;
        if (s.edit && s.b > a && s.a < b) setT(s.el, s.t.slice(0, Math.max(0, a - s.a)) + s.t.slice(Math.max(0, b - s.a)));
        else if (!s.edit && s.a >= a && s.b <= b) s.el.remove();
      });
      if (host) setT(host.el, host.t.slice(0, Math.max(0, a - host.a)) + text + host.t.slice(Math.max(0, b - host.a)));
      else if (text) splice(p, a, a, text);
    }
    const caret = (el) => { const s = getSelection(), r = document.createRange(); r.selectNodeContents(el); r.setEnd(s.anchorNode, s.anchorOffset); return r.toString().length; };

    function para(p) {
      const el = make('div', 'dx-p'), pPr = one(p, 'pPr'), style = styles.get(attr(one(pPr, 'pStyle'), 'val'));
      css(el, base[0], base[1]); if (style) css(el, one(style, 'pPr'), one(style, 'rPr')); css(el, pPr, null);
      segments(p).forEach((s) => { const span = make('span'); span.textContent = s.t; css(span, null, one(s.el.parentNode, 'rPr')); el.append(span); });
      if (p.getElementsByTagNameNS(W, 'drawing').length) el.dataset.img = '1';
      pmap.set(el, p); if (window.QLWordUI) window.QLWordUI.decorate(el, p);
      if (!canEdit) return el;
      el.contentEditable = 'true'; el.spellcheck = false;
      el.addEventListener('input', () => {
        const old = plain(textOf(p)), now = plain(el.textContent);
        let a = 0, z = 0;
        while (a < old.length && a < now.length && old[a] === now[a]) a++;
        while (z < old.length - a && z < now.length - a && old[old.length - 1 - z] === now[now.length - 1 - z]) z++;
        change(p, a, old.length - z, now.slice(a, now.length - z));
        onChange(true);
      });
      el.addEventListener('paste', (e) => { e.preventDefault(); document.execCommand('insertText', false, e.clipboardData.getData('text/plain').replace(/\s*\n\s*/g, ' ')); });
      el.addEventListener('drop', (e) => e.preventDefault());
      el.addEventListener('keydown', (e) => {
        if (e.isComposing) return;
        if (e.key === 'Enter') {   // thêm dòng mới, cùng định dạng
          e.preventDefault();
          const at = caret(el), rest = textOf(p).slice(at), np = p.cloneNode(false), segs = segments(p);
          const from = segs.find((s) => s.b >= at) || segs[segs.length - 1];
          if (pPr) { const c = pPr.cloneNode(true); kids(c, 'sectPr').forEach((x) => x.remove()); np.append(c); }
          addRun(np, rest, null);
          const rPr = from && one(from.el.parentNode, 'rPr');
          if (rPr) kids(np, 'r')[0].prepend(rPr.cloneNode(true));
          if (rest) change(p, at, at + rest.length, '');
          p.after(np);
          const ne = para(np); el.replaceWith(para(p), ne); ne.focus(); onChange();
        } else if (e.key === 'Backspace' && !el.textContent && !el.dataset.img && !(pPr && one(pPr, 'sectPr')) && el.parentNode.querySelectorAll(':scope > .dx-p').length > 1) {
          e.preventDefault();
          const near = el.previousElementSibling || el.nextElementSibling;
          p.remove(); el.remove(); if (near) near.focus(); onChange();
        }
      });
      return el;
    }
    function blocks(node, box) {
      for (const c of node.children) {
        if (c.localName === 'p') box.append(para(c));
        else if (c.localName === 'sdt') { const x = one(c, 'sdtContent'); if (x) blocks(x, box); }
        else if (c.localName === 'tbl') {
          const t = make('table', 'dx-t'), borders = one(one(c, 'tblPr'), 'tblBorders');
          if ((borders && ['single', 'double'].includes(attr(one(borders, 'insideH') || one(borders, 'top'), 'val'))) || /grid/i.test(attr(one(one(c, 'tblPr'), 'tblStyle'), 'val') || '')) t.classList.add('lines');
          kids(c, 'tr').forEach((tr) => {
            const row = t.insertRow();
            kids(tr, 'tc').forEach((tc) => { const cell = row.insertCell(), pr = one(tc, 'tcPr'); cell.colSpan = +attr(one(pr, 'gridSpan'), 'val') || 1; blocks(tc, cell); });
          });
          if (attr(one(one(c, 'tblPr'), 'tblLayout'), 'type') === 'fixed') {   // giữ đúng độ rộng cột như trong Word
            const pt = (n) => (+n || 0) / 20 + 'pt', widths = [...c.getElementsByTagNameNS(W, 'gridCol')].map((g) => +attr(g, 'w') || 0);
            const group = make('colgroup');
            widths.forEach((w) => { const col = make('col'); col.style.width = pt(w); group.append(col); });
            t.prepend(group);
            t.style.tableLayout = 'fixed'; t.style.width = pt(widths.reduce((a, b) => a + b, 0)); t.style.maxWidth = '100%';
            t.style.marginLeft = pt(attr(one(one(c, 'tblPr'), 'tblInd'), 'w'));
            const mar = one(one(c, 'tblPr'), 'tblCellMar');   // chỉ bỏ lề trái khi chính bảng khai báo lề 0
            if (attr(one(mar, 'left'), 'w') === '0') for (const cell of t.querySelectorAll('td')) cell.style.padding = '0 3pt 0 0';
          }
          box.append(t);
        }
      }
    }
    const el = make('div', 'dx-page');
    blocks(all(xml, 'body')[0], el);
    const save = async () => { files.set('word/document.xml', enc.encode(new XMLSerializer().serializeToString(xml))); return zip(files); };
    const shortened = shorten(all(xml, 'body')[0]) + dropNotes(all(xml, 'body')[0]) + tabulate(all(xml, 'body')[0]);
    if (shortened) { el.replaceChildren(); blocks(all(xml, 'body')[0], el); if (canEdit && onChange && !onChange.quiet) setTimeout(onChange, 0); }   // đổi mã cũ và tự lưu
    // lịch sử Hoàn tác / Làm lại: chụp thân văn bản sau mỗi thay đổi (gõ liên tục được gộp làm một bước)
    let history = null;
    if (canEdit && onChange) {
      const notify = onChange, body = () => all(xml, 'body')[0], snap = () => body().cloneNode(true);
      const past = [], future = [];
      let now = snap(), time = 0, typed = false;
      onChange = (typing) => {
        if (!(typing === true && typed && Date.now() - time < 800)) { past.push(now); if (past.length > 50) past.shift(); }
        future.length = 0; now = snap(); typed = typing === true; time = Date.now();
        notify();
      };
      const step = (from, to) => {
        if (!from.length) return false;
        to.push(now); now = from.pop(); typed = false;
        body().replaceChildren(...now.cloneNode(true).children);
        notify();
        return true;
      };
      history = { undo: () => step(past, future), redo: () => step(future, past) };
    }
    if (!window.QLWordUI) return { el, save };
    if (!canEdit) return window.QLWordUI.wrap({ xml, page: el, pmap, save, readOnly: true });   // chỉ xem / xem trước: vẫn chia trang
    const render = () => { el.replaceChildren(); blocks(all(xml, 'body')[0], el); };
    return window.QLWordUI.wrap({ xml, page: el, render, pmap, onChange, save, change, fields, textOf, splice, history, toCodes: () => toCodes(all(xml, 'body')[0], fields) });
  }

  // Mẫu Word có sẵn cho mọi người dùng (dự án chưa tải mẫu riêng thì dùng file này)
  const BUILTIN = { 'MAU-NKTC': '/data/mau/MAU-NKTC.docx' };
  async function builtin(code) {
    const r = await fetch(BUILTIN[code]);
    if (!r.ok) throw new Error('Không tải được file mẫu có sẵn.');
    return r.arrayBuffer();
  }
  window.QLDocx = { KNOWN, BUILTIN, builtin, editor, fill, pages, inspect, zip, toB64, fromB64, download };
})();
