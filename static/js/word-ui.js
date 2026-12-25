/* Phân trang + thước + thanh công cụ cho trình sửa .docx. Mọi lệnh sửa thẳng XML rồi vẽ lại. */
(function () {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const kid = (e, n) => e && [...e.children].find((c) => c.localName === n);
  const kids = (e, n) => [...e.children].filter((c) => c.localName === n);
  const val = (e, n, a = 'val') => { const x = kid(e, n); return x ? x.getAttributeNS(W, a) : null; };
  const make = (e, n, at = {}) => { const x = e.ownerDocument.createElementNS(W, 'w:' + n); for (const k in at) x.setAttributeNS(W, 'w:' + k, at[k]); return x; };
  const ORDER = {
    rPr: 'rStyle rFonts b bCs i iCs caps smallCaps strike vanish color spacing w kern position sz szCs highlight u effect shd vertAlign lang',
    pPr: 'pStyle keepNext keepLines pageBreakBefore numPr pBdr shd tabs spacing ind jc rPr sectPr',
    tcPr: 'tcW gridSpan vMerge tcBorders shd vAlign',
  };
  // đặt (at) hoặc bỏ (null) một thuộc tính, đúng thứ tự Word yêu cầu
  function set(owner, group, name, at) {
    let pr = kid(owner, group);
    if (!pr) owner.prepend(pr = make(owner, group));
    const old = kid(pr, name); if (old) old.remove();
    if (!at) return;
    const order = ORDER[group].split(' '), i = order.indexOf(name);
    pr.insertBefore(make(owner, name, at), [...pr.children].find((c) => order.indexOf(c.localName) > i) || null);
  }
  const on = (r, n) => { const x = kid(r, n); return !!x && !['0', 'false', 'none'].includes(x.getAttributeNS(W, 'val')); };

  function decorate(el, p) {
    const pp = kid(p, 'pPr'), sp = kid(pp, 'spacing'), num = (e, a) => +((e && e.getAttributeNS(W, a)) || 0) / 20;
    const ind = kid(pp, 'ind');
    el.style.marginLeft = num(ind, 'left') + 'pt'; el.style.textIndent = (num(ind, 'firstLine') - num(ind, 'hanging')) + 'pt';
    if (sp && sp.getAttributeNS(W, 'line')) el.style.lineHeight = (sp.getAttributeNS(W, 'line') / 240) * 1.15;
    const runs = [...p.getElementsByTagNameNS(W, 'r')].flatMap((r) => [...r.children].filter((c) => ['t', 'tab', 'br'].includes(c.localName)).map(() => kid(r, 'rPr')));
    [...el.children].forEach((s, i) => {
      const r = runs[i]; if (!r) return;
      const f = val(r, 'rFonts', 'ascii'), c = val(r, 'color'), bg = val(r, 'shd', 'fill'), hi = val(r, 'highlight');
      if (f) s.style.fontFamily = `"${f}"`;
      if (c && c !== 'auto') s.style.color = '#' + c;
      if (bg && bg !== 'auto') s.style.background = '#' + bg;
      if (hi && hi !== 'none') s.style.background = hi;
      s.style.textDecoration = [on(r, 'u') && 'underline', on(r, 'strike') && 'line-through'].filter(Boolean).join(' ');
    });
  }

  // tách run tại vị trí ký tự để định dạng đúng phần bôi đen; trả các run trong [a, b)
  function split(p, a, b) {
    const len = (r) => [...r.children].reduce((n, c) => n + (c.localName === 't' ? c.textContent.length : ['tab', 'br'].includes(c.localName) ? 1 : 0), 0);
    const cut = (at) => {
      let pos = 0;
      for (const r of [...p.getElementsByTagNameNS(W, 'r')]) {
        const n = len(r);
        if (at > pos && at < pos + n) {
          const next = r.cloneNode(true);
          [[r, 0, at - pos], [next, at - pos, n]].forEach(([run, x, y]) => {
            let q = 0;
            [...run.children].forEach((c) => {
              if (c.localName === 'rPr') return;
              const l = c.localName === 't' ? c.textContent.length : 1, from = Math.max(x - q, 0), to = Math.min(y - q, l);
              q += l;
              if (to <= from) c.remove(); else if (c.localName === 't') { c.textContent = c.textContent.slice(from, to); c.setAttribute('xml:space', 'preserve'); }
            });
          });
          return r.after(next);
        }
        pos += n;
      }
    };
    cut(a); cut(b);
    let pos = 0;
    return [...p.getElementsByTagNameNS(W, 'r')].filter((r) => { const s = pos; pos += len(r); return s >= a && pos <= b && pos > s; });
  }

  // tô đỏ {trường trộn} ở chế độ sửa: chỉ tô trên màn hình (CSS Highlight), không đổi nội dung file Word
  function paintFields() {
    if (!window.Highlight || !window.CSS || !CSS.highlights) return;
    const marks = new Highlight();
    document.querySelectorAll('.dx-edit .dx-p').forEach((box) => {
      const found = [...box.textContent.matchAll(/\{\s*(\w+)\s*\}/g)].filter((m) => window.QLDocx.KNOWN.has(m[1]) || /^(ky|cdt|tvqlda|tvtk|tvgs|nttc|tn|tg_bat_dau|tg_ket_thuc|ngay_lap)_/.test(m[1]));
      if (!found.length) return;
      const nodes = [], walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
      for (let n; (n = walker.nextNode());) nodes.push(n);
      const point = (at) => { for (const n of nodes) { if (at <= n.length) return [n, at]; at -= n.length; } };
      for (const m of found) {
        const r = document.createRange();
        r.setStart(...point(m.index)); r.setEnd(...point(m.index + m[0].length));
        marks.add(r);
      }
    });
    CSS.highlights.set('dx-field', marks);
  }

  // ---------- tự nhận diện trường trộn (theo nhãn) ----------
  const ALIAS = { ten_cong_viec: ['công việc nghiệm thu', 'đối tượng nghiệm thu', 'tên công việc'], ly_trinh: ['lý trình', 'cao độ', 'vị trí'], so_pyc: ['phiếu yêu cầu số'], so: ['biên bản số'] };
  const norm = (s) => String(s).normalize('NFC').toLowerCase().replace(/\s+/g, ' ');
  function detect(xml, fields, textOf) {
    const labels = [];
    fields.forEach(([, list]) => list.forEach(([code, label]) => {
      if (!code.startsWith('ky_')) [label, ...(ALIAS[code] || [])].forEach((w) => labels.push([norm(w), code]));
    }));
    const has = (code) => labels.some((l) => l[1] === code);
    const match = (s) => {   // nhãn nằm sát chỗ trống nhất; bằng nhau thì lấy nhãn dài hơn
      let best = '', score = -1;
      const t = norm(s);
      for (const [w, code] of labels) {
        const i = w.length > 2 ? t.lastIndexOf(w) : -1, v = i < 0 ? -1 : (i + w.length) * 100 + w.length;
        if (v > score) { score = v; best = code; }
      }
      return best;
    };
    const ps = [...xml.getElementsByTagNameNS(W, 'p')], out = [];
    let carry = '';   // nhãn kết thúc bằng ":" chờ chỗ trống ở đoạn sau
    ps.forEach((p) => {
      const text = textOf(p);
      if (/\{\w+\}/.test(text)) { carry = ''; return; }
      let last = 0, found = false;
      for (const m of text.matchAll(/…[….]*|\.{3,}[….]*/g)) {
        const before = text.slice(last, m.index), head = text.slice(0, m.index);
        last = m.index + m[0].length; found = true;
        if (/(ngày|tháng|năm|giờ)[\s:,]*$/i.test(before)) continue;   // ngày giờ đã được tự điền
        let code = match(before) || (head.trim() ? '' : match(carry));
        if (/số\s*:?\s*$/i.test(before)) code = /^\s*\/\s*PYC/i.test(text.slice(last)) ? 'so_pyc' : code || 'so';
        out.push({ p, a: m.index, b: last, code: has(code) ? code : '', text: (head.trim() ? head.slice(-40) : carry) + ' ▢' });
      }
      if (!found && /:\s*$/.test(text)) {
        const next = ps[ps.indexOf(p) + 1], code = match(text);
        if (code && !(next && /^[\s….]*[….]{3}|^\s*…/.test(textOf(next)))) out.push({ p, a: text.length, b: text.length, code, text: text.slice(-40) + ' ▢' });
      }
      const cell = p.parentNode, prev = cell.localName === 'tc' && cell.previousElementSibling;
      if (!text.trim() && prev && prev.localName === 'tc') {   // ô trống cạnh ô nhãn
        const label = [...prev.getElementsByTagNameNS(W, 'p')].map(textOf).join(' '), code = match(label);
        if (code) out.push({ p, a: 0, b: 0, code, text: label.slice(-40) + ' ▢' });
      }
      if (text.trim()) carry = /:\s*$/.test(text) ? text.trim() : '';
    });
    return out;
  }

  function wrap({ xml, page, render, pmap, onChange, save, change, fields, readOnly, textOf, splice, toCodes, history }) {
    const body = xml.getElementsByTagNameNS(W, 'body')[0], sect = kid(body, 'sectPr');
    const dim = (n, a, d) => +(val(sect, n, a) || d) / 15;   // twip -> px
    const G = { w: dim('pgSz', 'w', 11906), h: dim('pgSz', 'h', 16838), t: dim('pgMar', 'top', 1134), b: dim('pgMar', 'bottom', 1134), l: dim('pgMar', 'left', 1701), r: dim('pgMar', 'right', 1134) };
    const GAP = 20, sheets = document.createElement('div'), paper = document.createElement('div'), ruler = document.createElement('div');
    page.style.cssText = `width:${G.w}px;padding:${G.t}px ${G.r}px ${G.b}px ${G.l}px`;
    let frame = 0;
    function paginate() {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(() => {
        page.querySelectorAll('.dx-gap').forEach((x) => x.remove());
        const blocks = [...page.querySelectorAll(':scope > .dx-p, :scope > table > tbody > tr')];
        blocks.forEach((x) => { if (x.tagName !== 'TR') x.style.marginTop = ''; });
        // ngắt trang: pageBreakBefore, <w:br type="page">, ngắt section (trừ loại continuous)
        const sects = [...xml.getElementsByTagNameNS(W, 'sectPr')];
        const newPage = (s) => { const next = sects[sects.indexOf(s) + 1]; return !!next && val(next, 'type') !== 'continuous'; };
        const breaks = (x) => {
          let before = false, after = false;
          for (const e of x.tagName === 'TR' ? x.querySelectorAll('.dx-p') : [x]) {
            const p = pmap.get(e); if (!p) continue;
            const pr = kid(p, 'pPr'), flag = kid(pr, 'pageBreakBefore'), sect = kid(pr, 'sectPr');
            if (flag && !['0', 'false'].includes(flag.getAttributeNS(W, 'val'))) before = true;
            let text = false;   // ngắt trang đứng trước chữ thì cả đoạn sang trang mới
            for (const c of p.getElementsByTagNameNS(W, '*')) {
              if (c.localName === 't' && c.textContent.trim()) text = true;
              else if (c.localName === 'br' && c.getAttributeNS(W, 'type') === 'page') { if (text) after = true; else before = true; }
            }
            if (sect && newPage(sect)) after = true;
          }
          return { before, after };
        };
        let n = 0, force = false;
        // dòng trống không tự mở trang mới; trống / ngắt trang ở cuối file thì bỏ qua (tránh trang trắng)
        const real = (x) => x.tagName === 'TR' || !!x.textContent.trim() || x.hasAttribute('data-img') || !!x.querySelector('img');
        const lastReal = blocks.reduce((last, x, i) => (real(x) ? i : last), -1);
        for (const [i, x] of blocks.entries()) {
          if (i > lastReal) break;
          const top = x.getBoundingClientRect().top - page.getBoundingClientRect().top, h = x.offsetHeight, start = n * (G.h + GAP) + G.t, end = start + G.h - G.t - G.b;
          const brk = breaks(x);
          if ((force || brk.before || (real(x) && top + h > end)) && top > start + 1) {
            const push = (++n) * (G.h + GAP) + G.t - top;
            if (x.tagName === 'TR') { const g = document.createElement('tr'); g.className = 'dx-gap'; g.style.height = push + 'px'; x.before(g); } else x.style.marginTop = push + 'px';
          }
          force = brk.after;
        }
        sheets.replaceChildren(...Array.from({ length: n + 1 }, (_, i) => { const s = document.createElement('i'); s.style.cssText = `top:${i * (G.h + GAP)}px;height:${G.h}px`; s.dataset.n = `Trang ${i + 1}/${n + 1}`; return s; }));
        paper.style.height = (n + 1) * (G.h + GAP) + 'px';
        paintFields();
      });
    }

    let sel = [], cur = null, multi = false;   // multi: đang quét nhiều đoạn / nhiều ô
    const offset = (el, node, at) => { const r = document.createRange(); r.selectNodeContents(el); r.setEnd(node, at); return r.toString().length; };
    function remember() {
      if (multi) return;
      const s = getSelection(); if (!s.rangeCount || !page.contains(s.anchorNode)) return;
      const range = s.getRangeAt(0);
      sel = [...page.querySelectorAll('.dx-p')].filter((e) => range.intersectsNode(e)).map((e) => ({ p: pmap.get(e), a: e.contains(range.startContainer) ? offset(e, range.startContainer, range.startOffset) : 0, b: e.contains(range.endContainer) ? offset(e, range.endContainer, range.endOffset) : e.textContent.length }));
      if (sel[0]) cur = sel[0].p;
      reflect();
    }
    const redraw = () => { render(); paginate(); reflect(); if (multi) paintSel(); };
    const run = (fn) => { if (!sel.length) return; fn(); redraw(); onChange(); };
    const chars = (fn) => run(() => sel.forEach(({ p, a, b }) => split(p, a, b > a ? b : p.textContent.length).forEach(fn)));
    const rp = (name, at) => chars((r) => set(r, 'rPr', name, at));
    const toggle = (name, at = {}) => { let off; chars((r) => { if (off === undefined) off = on(r, name); set(r, 'rPr', name, off ? (name === 'u' ? { val: 'none' } : { val: '0' }) : at); }); };
    const paras = (fn) => run(() => sel.forEach(({ p }) => fn(p)));
    const pp = (name, at) => paras((p) => set(p, 'pPr', name, at));
    const size = (d) => chars((r) => set(r, 'rPr', 'sz', { val: Math.max(2, +(val(kid(r, 'rPr'), 'sz') || 22) + d) }));
    const indent = (d) => paras((p) => set(p, 'pPr', 'ind', { left: Math.max(0, +(val(kid(p, 'pPr'), 'ind', 'left') || 0) + d) }));
    const recase = (mode) => chars((r) => kids(r, 't').forEach((t) => { const s = t.textContent; t.textContent = mode === 'u' ? s.toLocaleUpperCase('vi') : mode === 'l' ? s.toLocaleLowerCase('vi') : s.toLocaleLowerCase('vi').replace(/(^|\s)\S/g, (c) => c.toLocaleUpperCase('vi')); }));
    const clear = () => chars((r) => { const x = kid(r, 'rPr'); if (x) x.remove(); });

    // ----- bảng -----
    const at = () => { const tc = cur && cur.parentNode; return tc && tc.localName === 'tc' ? { tc, tr: tc.parentNode, tbl: tc.parentNode.parentNode, i: kids(tc.parentNode, 'tc').indexOf(tc) } : null; };
    const blank = (tc) => { const c = tc.cloneNode(true); [...c.children].forEach((x) => { if (x.localName !== 'tcPr') x.remove(); }); c.append(make(c, 'p')); return c; };
    const table = (fn) => { const t = at(); if (t) run(() => fn(t)); };
    const EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
    const borders = (kind) => table(({ tbl }) => {
      const pr = kid(tbl, 'tblPr'), old = kid(pr, 'tblBorders'); if (old) old.remove();
      const b = make(tbl, 'tblBorders'); EDGES.forEach((e) => b.append(make(tbl, e, { val: kind, sz: 4, space: 0, color: 'auto' })));
      pr.insertBefore(b, [...pr.children].find((c) => ['shd', 'tblLayout', 'tblCellMar', 'tblLook'].includes(c.localName)) || null);
      [...tbl.getElementsByTagNameNS(W, 'tcBorders')].forEach((x) => x.remove());
    });
    const newTable = () => {
      const [r, c] = (prompt('Số dòng x số cột', '3x3') || '').split(/\D+/).map(Number);
      if (!(r > 0 && c > 0 && r <= 100 && c <= 20)) return;
      run(() => {
        const t = make(body, 'tbl'), pr = make(body, 'tblPr'), grid = make(body, 'tblGrid'), b = make(body, 'tblBorders'), w = Math.floor(((G.w - G.l - G.r) * 15) / c);
        EDGES.forEach((e) => b.append(make(body, e, { val: 'single', sz: 4, space: 0, color: 'auto' })));
        pr.append(make(body, 'tblW', { w: w * c, type: 'dxa' }), b); t.append(pr, grid);
        for (let j = 0; j < c; j++) grid.append(make(body, 'gridCol', { w }));
        for (let i = 0; i < r; i++) { const tr = make(body, 'tr'); for (let j = 0; j < c; j++) { const tc = make(body, 'tc'); tc.append(make(body, 'p')); tr.append(tc); } t.append(tr); }
        let top = cur; while (top.parentNode !== body) top = top.parentNode;
        top.after(t, make(body, 'p'));
      });
    };

    const bar = document.createElement('div'); bar.className = 'dx-tools';
    let row, group;
    const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html) e.innerHTML = html; return e; };
    const newRow = () => { bar.append(row = el('div', 'dx-row')); newGroup(); };
    const newGroup = () => row.append(group = el('div', 'dx-grp'));
    const svg = (d) => `<svg viewBox="0 0 16 16" aria-hidden="true"><path d="${d}"/></svg>`;
    const lines = (a, b) => svg(`M2 3h12M${a} 6.5h${b}M2 10h12M${a} 13.5h${b}`);
    const GRID = 'M2 2h12v12H2zM2 6h12M2 10h12M6 2v12M10 2v12';
    const btn = (html, title, fn) => { const b = el('button', '', html); b.type = 'button'; b.title = title; b.setAttribute('aria-label', title); b.onmousedown = (e) => e.preventDefault(); b.onclick = fn; group.append(b); return b; };
    // ô chọn hiện chữ (phông, cỡ)
    const combo = (label, items, fn, cls) => { const s = el('select', cls); s.title = label; s.setAttribute('aria-label', label); s.append(new Option(label, ''), ...items.map((x) => new Option(...[].concat(x)))); s.onchange = () => { if (s.value) fn(s.value); }; group.append(s); return s; };
    // nút biểu tượng mở danh sách: select trong suốt nằm đè lên
    const menu = (html, title, items, fn) => { const l = el('label', 'dx-menu', html + '<i></i>'), s = el('select'); l.title = title; s.setAttribute('aria-label', title); s.append(new Option(title, ''), ...items.map((x) => new Option(...[].concat(x)))); s.onchange = () => { if (s.value) fn(s.value); s.value = ''; }; l.append(s); group.append(l); };
    const color = (html, title, v, fn) => { const l = el('label', 'dx-color', html), i = el('input'); i.type = 'color'; i.value = v; l.title = title; i.setAttribute('aria-label', title); l.style.setProperty('--c', v); i.onchange = () => { l.style.setProperty('--c', i.value); fn(i.value.slice(1)); }; l.append(i); group.append(l); };

    newRow();
    const travel = (kind) => { if (!history || !history[kind]()) return; dropMulti(); sel = []; cur = null; redraw(); };
    btn(svg('M6 3 2.5 6.5 6 10M2.5 6.5H10a3.5 3.5 0 0 1 0 7H7'), 'Hoàn tác (Ctrl+Z)', () => travel('undo'));
    btn(svg('M10 3l3.5 3.5L10 10M13.5 6.5H6a3.5 3.5 0 0 0 0 7h3'), 'Làm lại (Ctrl+Y)', () => travel('redo'));
    newGroup();
    const font = combo('Phông chữ', ['Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Verdana', 'Cambria'], (f) => rp('rFonts', { ascii: f, hAnsi: f, cs: f, eastAsia: f }), 'dx-font');
    const sz = combo('Cỡ', [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28, 36].map(String), (v) => rp('sz', { val: v * 2 }), 'dx-size');
    btn('A<sup>▲</sup>', 'Tăng cỡ chữ', () => size(2)); btn('<small>A</small><sup>▼</sup>', 'Giảm cỡ chữ', () => size(-2));
    newGroup();
    const marks = {
      b: btn('<b>B</b>', 'Đậm', () => toggle('b')), i: btn('<em>I</em>', 'Nghiêng', () => toggle('i')),
      u: btn('<u>U</u>', 'Gạch chân', () => toggle('u', { val: 'single' })), strike: btn('<s>S</s>', 'Gạch ngang', () => toggle('strike')),
    };
    newGroup();
    color('<b>A</b>', 'Màu chữ', '#c00000', (c) => rp('color', { val: c }));
    menu(svg('M3 11l1-3 6-6 3 3-6 6-3 1M2 14.5h12'), 'Tô sáng', [['Vàng', 'yellow'], ['Xanh lá', 'green'], ['Xanh lơ', 'cyan'], ['Bỏ tô sáng', 'none']], (v) => rp('highlight', { val: v }));
    color(svg('M7 2l6 6-5 4-5-5 4-5M3 7h10'), 'Màu nền chữ', '#ffff00', (c) => rp('shd', { val: 'clear', color: 'auto', fill: c }));
    newGroup();
    menu('Aa', 'Đổi hoa/thường', [['IN HOA', 'u'], ['chữ thường', 'l'], ['Hoa Đầu Từ', 't']], recase);
    btn(svg('M9 2l5 5-6 6H5L2 10zM5.5 5.5l5 5M8 14h6'), 'Xóa định dạng', clear);

    newRow();
    const aligns = { left: btn(lines(2, 8), 'Căn trái', () => pp('jc', { val: 'left' })), center: btn(lines(4, 8), 'Căn giữa', () => pp('jc', { val: 'center' })), right: btn(lines(6, 8), 'Căn phải', () => pp('jc', { val: 'right' })), both: btn(lines(2, 12), 'Căn đều', () => pp('jc', { val: 'both' })) };
    newGroup();
    btn(svg('M2 3h12M8 6.5h6M8 10h6M2 13.5h12M5 6 2.5 8.2 5 10.500'), 'Giảm thụt lề', () => indent(-567));
    btn(svg('M2 3h12M8 6.5h6M8 10h6M2 13.5h12M2.500 6 5 8.2 2.5 10.500'), 'Tăng thụt lề', () => indent(567));
    menu(svg('M8 3h6M8 8h6M8 13h6M4 3v10M2 5l2-2 2 2M2 11l2 2 2-2'), 'Giãn dòng', ['1', '1.15', '1.5', '2'], (v) => pp('spacing', { line: Math.round(v * 240), lineRule: 'auto' }));
    newGroup();
    btn(svg(GRID) + '<span>Bảng</span>', 'Chèn bảng', newTable);
    menu(svg('M2 2h9v5M2 2v11h5M2 6h9M6 2v11M12 9v6M9 12h6'), 'Dòng, cột', [['Thêm dòng', 'r+'], ['Xóa dòng', 'r-'], ['Thêm cột', 'c+'], ['Xóa cột', 'c-'], ['Xóa bảng', 't-']], (k) => table(({ tr, tbl, i }) => {
      const rows = kids(tbl, 'tr'), grid = kid(tbl, 'tblGrid');
      if (k === 'r+') { const n = tr.cloneNode(false); kids(tr, 'tc').forEach((c) => n.append(blank(c))); tr.after(n); }
      else if (k === 'r-') {
        const gone = new Set(multi ? sel.map(({ p }) => p.parentNode.parentNode).filter((r) => rows.includes(r)) : [tr]);
        if (rows.length > gone.size) { gone.forEach((r) => r.remove()); dropMulti(); }
      }
      else if (k === 'c+') { rows.forEach((r) => { const c = kids(r, 'tc')[i]; if (c) c.after(blank(c)); }); const g = grid && kids(grid, 'gridCol')[i]; if (g) g.after(g.cloneNode()); }
      else if (k === 'c-' && kids(tr, 'tc').length > 1) { rows.forEach((r) => { const c = kids(r, 'tc')[i]; if (c) c.remove(); }); const g = grid && kids(grid, 'gridCol')[i]; if (g) g.remove(); }
      else if (k === 't-') { if (tbl.parentNode.localName === 'tc') tbl.parentNode.append(make(tbl, 'p')); tbl.remove(); }
    }));
    menu(svg(GRID), 'Viền bảng', [['Có viền', 'single'], ['Không viền', 'nil']], borders);
    menu(svg('M2 2h12v12H2zM5 6.5h6M5 9.5h6'), 'Căn dọc ô', [['Trên', 'top'], ['Giữa', 'center'], ['Dưới', 'bottom']], (v) => table(({ tc }) => set(tc, 'tcPr', 'vAlign', { val: v })));

    // ----- bảng trường trộn (như Mail Merge): chọn trường, nhấn Insert để chèn {mã} tại con trỏ -----
    function mergeLayout(view) {
      const side = el('div', 'dx-fields'), hint = el('small', '', 'Đặt con trỏ trong văn bản, chọn trường rồi nhấn <b>Insert</b> (hoặc nhấp đúp).');
      hint.setAttribute('role', 'status');
      let picked = null;
      const insert = () => {
        if (!picked) { hint.textContent = 'Hãy chọn một trường trong danh sách.'; return; }
        if (!sel[0] || !page.querySelector('.dx-p') || !body.contains(sel[0].p)) { hint.textContent = 'Hãy bấm vào chỗ cần chèn trong văn bản trước.'; return; }
        const { p, a } = sel[0], b = sel.length > 1 ? a : Math.max(a, sel[0].b), text = `{${picked.dataset.code}}`, end = a + text.length;
        run(() => change(p, a, b, text));
        hint.textContent = `Đã chèn ${text}`;
        const box = [...page.querySelectorAll('.dx-p')].find((x) => pmap.get(x) === p);
        if (!box) return;
        box.focus({ preventScroll: true });
        const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
        for (let node, left = end; (node = walker.nextNode()); left -= node.length) if (left <= node.length) { getSelection().collapse(node, left); break; }
        sel = [{ p, a: end, b: end }];   // chèn tiếp ngay sau trường vừa chèn
      };
      const button = (cls, html, fn) => { const x = el('button', cls, html); x.type = 'button'; x.onmousedown = (e) => e.preventDefault(); x.onclick = fn; return x; };
      side.append(el('strong', '', 'Trường trộn'), hint, button('dx-ins', 'Chèn (Insert)', insert));
      fields.forEach(([title, list]) => {
        side.append(el('em', '', title));
        list.forEach(([code, label]) => {
          const x = button('dx-field', `<span>${label}</span><code>{${code}}</code>`, () => {
            if (picked) picked.classList.remove('on');
            picked = x; x.classList.add('on');
          });
          x.dataset.code = code; x.ondblclick = insert; side.append(x);
        });
      });
      const list = el('div', 'dx-sugs');
      let found = [];
      const domOf = (p) => [...page.querySelectorAll('.dx-p')].find((x) => pmap.get(x) === p);
      const mark = () => {   // tô vàng các chỗ được gợi ý
        if (!window.Highlight || !CSS.highlights) return;
        const hl = new Highlight();
        found.forEach((s) => { const x = domOf(s.p); if (x) { const r = document.createRange(); r.selectNodeContents(x); hl.add(r); } });
        CSS.highlights.set('dx-sug', hl);
      };
      const apply = () => {
        const chosen = found.filter((s) => s.check.checked && s.pick.value && s.p.isConnected).reverse();
        if (!chosen.length) return;
        chosen.forEach((s) => {
          const code = `{${s.pick.value}}`;
          if (s.a === s.b && s.a) splice(s.p, s.a - 1, s.a, textOf(s.p).slice(s.a - 1) + ' ' + code);
          else splice(s.p, s.a, s.b, code);
        });
        found = []; list.replaceChildren(); mark(); redraw(); onChange();
      };
      const scan = () => {
        found = detect(xml, fields, textOf);
        list.replaceChildren(el('small', '', found.length ? `Tìm thấy ${found.length} chỗ trống. Kiểm tra rồi bấm Chèn.` : 'Không tìm thấy chỗ trống phù hợp.'));
        found.forEach((s) => {
          const row = el('div', 'dx-sug'), name = el('span'), check = el('input'), pick = el('select');
          check.type = 'checkbox'; check.checked = !!s.code; name.textContent = s.text;
          pick.append(new Option('— chọn trường —', ''));
          fields.forEach(([, items]) => items.forEach(([code, label]) => pick.append(new Option(label, code))));
          pick.value = s.code; pick.onchange = () => { check.checked = !!pick.value; };
          name.onclick = () => { const x = domOf(s.p); if (x) x.scrollIntoView({ block: 'center', behavior: 'smooth' }); };
          s.check = check; s.pick = pick; row.append(check, name, pick); list.append(row);
        });
        if (found.length) list.append(button('dx-ins', 'Chèn các trường đã chọn', apply), button('', 'Bỏ qua', () => { found = []; list.replaceChildren(); mark(); }));
        mark();
      };
      const note = el('small');
      const convert = () => {
        const n = toCodes();
        if (!n) { note.textContent = 'Mẫu đã chuyển rồi, hoặc không có chỗ nào tự điền.'; return; }
        note.textContent = `Đã chèn mã vào ${n} vị trí. Mẫu này không tự điền nữa; bấm Hoàn tác nếu muốn trả lại.`;
        redraw(); onChange();
      };
      side.children[2].after(button('dx-ins', 'Chuyển tự điền thành mã', convert), note, button('dx-ins', 'Tự nhận diện trường', scan), list);
      const work = el('div', 'dx-work'); work.append(side, view);
      work.addEventListener('keydown', (e) => { if (e.key === 'Insert' && !e.ctrlKey && !e.shiftKey && !e.altKey) { e.preventDefault(); insert(); } });
      return work;
    }

    // nút sáng theo định dạng tại con trỏ
    function reflect() {
      if (!sel[0] || !cur) return;
      const r = cur.getElementsByTagNameNS(W, 'r')[0], rpr = r && kid(r, 'rPr'), jc = val(cur, 'pPr') === null && kid(kid(cur, 'pPr') || cur, 'jc');
      for (const k in marks) marks[k].classList.toggle('on', !!rpr && on(rpr, k) && val(rpr, k) !== 'none');
      const a = jc ? jc.getAttributeNS(W, 'val') : 'left';
      for (const k in aligns) aligns[k].classList.toggle('on', k === a);
      font.value = (rpr && val(rpr, 'rFonts', 'ascii')) || ''; sz.value = rpr && val(rpr, 'sz') ? String(val(rpr, 'sz') / 2) : '';
    }
    const CSS_TOOLS = `.dx-tools{position:sticky;top:0;z-index:5;padding:4px 8px;background:#f8fafc;border-bottom:1px solid #d8dee6;color:#1f2937;font:13px/1 "Segoe UI",sans-serif}
.dx-row{display:flex;flex-wrap:wrap;align-items:center;padding:2px 0}.dx-grp{display:flex;align-items:center;gap:2px;padding:0 6px;border-right:1px solid #d8dee6}.dx-grp:first-child{padding-left:0}.dx-grp:last-child{border:0}
.dx-tools button,.dx-tools label{position:relative;box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center;gap:4px;min-width:30px;height:30px;margin:0;padding:0 6px;border:1px solid transparent;border-radius:4px;background:none;color:inherit;font:14px "Segoe UI",sans-serif;cursor:pointer}
.dx-tools button:hover,.dx-tools label:hover{background:#e8eef7}.dx-tools button.on{background:#dbeafe;border-color:#93c5fd}.dx-tools :focus-visible,.dx-tools label:focus-within{outline:2px solid #2563eb;outline-offset:-2px}
.dx-tools sup{font-size:7px;margin-left:-3px}.dx-tools svg{width:17px;height:17px;fill:none;stroke:currentColor;stroke-width:1.4;stroke-linecap:round;stroke-linejoin:round}
.dx-tools select.dx-font,.dx-tools select.dx-size{width:165px;height:30px;margin:0 2px 0 0;padding:0 6px;border:1px solid #cbd5e1;border-radius:4px;background:#fff;color:#1f2937;font:13px "Segoe UI",sans-serif}.dx-tools select.dx-size{width:64px}
.dx-menu i{border:3px solid transparent;border-top-color:#64748b;margin-top:3px}.dx-menu select,.dx-color input{position:absolute;inset:0;width:100%;height:100%;margin:0;padding:0;border:0;opacity:0;cursor:pointer}
.dx-color:after{content:"";position:absolute;left:7px;right:7px;bottom:3px;height:3px;background:var(--c)}
.dx-work{display:flex;align-items:flex-start;background:#e5e7eb}.dx-work>.dx-view{flex:1;min-width:0}
.dx-fields{box-sizing:border-box;position:sticky;top:84px;flex:none;display:flex;flex-direction:column;gap:3px;width:250px;max-height:calc(100vh - 230px);overflow:auto;margin:8px 0 8px 8px;padding:8px;background:#fff;border:1px solid #d8dee6;border-radius:6px;color:#1f2937;font:13px/1.3 "Segoe UI",sans-serif}
.dx-fields>*{flex:none}.dx-fields small{color:#64748b}.dx-fields em{margin-top:6px;font-weight:700;font-style:normal;color:#17324d}.dx-fields button{box-sizing:border-box;width:100%;text-align:left;cursor:pointer;border:1px solid transparent;border-radius:4px;background:none;color:inherit;font:inherit;padding:3px 6px}
.dx-fields .dx-field:hover{background:#e8eef7}.dx-fields .dx-field.on{background:#dbeafe;border-color:#93c5fd}.dx-field span,.dx-field code{display:block}.dx-field code{font-size:11px;color:#1d4ed8}
.dx-fields .dx-ins{text-align:center;background:#17324d;color:#fff}
@media (max-width:900px){.dx-work{flex-direction:column;align-items:stretch}.dx-fields{width:auto;max-height:170px;margin:8px 8px 0;z-index:4}}`;

    const style = document.createElement('style');
    style.textContent = CSS_TOOLS + '.dx-view{overflow:auto;background:#e5e7eb;padding:8px}.dx-ruler{height:18px;margin:0 auto 6px;font:10px/18px sans-serif;color:#555;position:relative}.dx-ruler span{position:absolute}.dx-paper{position:relative;margin:auto}.dx-paper>div>i{position:absolute;left:0;right:0;background:#fff;box-shadow:0 0 4px #0004}.dx-paper>div>i:after{content:attr(data-n);position:absolute;right:8px;bottom:6px;font:11px sans-serif;color:#888}.dx-paper .dx-page{position:relative;box-sizing:border-box;margin:0;background:none;box-shadow:none;border:0;max-width:none;min-height:0;color:#000}.dx-gap{border:0!important}';
    ruler.className = 'dx-ruler'; ruler.style.width = G.w + 'px';
    ruler.style.background = `linear-gradient(90deg,#ccc ${G.l}px,#fff ${G.l}px ${G.w - G.r}px,#ccc ${G.w - G.r}px)`;
    for (let i = 0, cm = 1440 / 15 / 2.54; i * cm < G.w; i++) { const s = document.createElement('span'); s.textContent = Math.abs(Math.round(i - G.l / cm)); s.style.left = i * cm + 'px'; ruler.append(s); }
    const view = document.createElement('div'), root = document.createElement('div');
    view.className = 'dx-view'; paper.className = 'dx-paper'; paper.style.width = G.w + 'px';
    paper.append(sheets, page); view.append(ruler, paper); root.append(style, bar, fields ? mergeLayout(view) : view);
    if (readOnly) {   // không thanh công cụ, không sửa
      root.replaceChildren(style, view);
      new ResizeObserver(() => paginate()).observe(view);
      return { el: root, save };
    }
    const life = new AbortController();
    // ----- quét nhiều hàng / nhiều ô bằng chuột; kéo mép phải của ô để chỉnh độ rộng cột -----
    const boxOf = (p) => [...page.querySelectorAll('.dx-p')].find((x) => pmap.get(x) === p);
    function paintSel() {
      page.querySelectorAll('.dx-picked').forEach((x) => x.classList.remove('dx-picked'));
      const hl = window.Highlight && CSS.highlights ? new Highlight() : null;
      for (const { p } of multi ? sel : []) {
        const x = boxOf(p); if (!x) continue;
        x.classList.add('dx-picked');
        if (hl) { const r = document.createRange(); r.selectNodeContents(x); hl.add(r); }
      }
      if (hl) CSS.highlights.set('dx-sel', hl);
    }
    function dropMulti() { if (!multi) return; multi = false; sel = []; paintSel(); }
    const whole = (x) => ({ p: pmap.get(x), a: 0, b: x.textContent.length });
    function between(from, to) {   // cùng bảng: khối ô chữ nhật; còn lại: mọi đoạn nằm giữa
      const a = from.closest('td'), b = to.closest('td');
      if (a && b && a !== b && a.closest('table') === b.closest('table')) {
        const rows = [...a.closest('table').rows].filter((r) => !r.classList.contains('dx-gap'));
        const col = (c) => [...c.parentNode.cells].slice(0, c.cellIndex).reduce((n, x) => n + x.colSpan, 0);
        const r1 = rows.indexOf(a.parentNode), r2 = rows.indexOf(b.parentNode);
        const c1 = Math.min(col(a), col(b)), c2 = Math.max(col(a) + a.colSpan, col(b) + b.colSpan);
        return rows.slice(Math.min(r1, r2), Math.max(r1, r2) + 1).flatMap((r) => [...r.cells].filter((c) => col(c) < c2 && col(c) + c.colSpan > c1)).flatMap((c) => [...c.querySelectorAll('.dx-p')]).map(whole);
      }
      const all = [...page.querySelectorAll('.dx-p')], i = all.indexOf(from), j = all.indexOf(to);
      return all.slice(Math.min(i, j), Math.max(i, j) + 1).map(whole);
    }
    const EDGE = 6;
    const edgeCell = (e) => { const c = e.target.closest && e.target.closest('td'); return c && page.contains(c) && Math.abs(c.getBoundingClientRect().right - e.clientX) <= EDGE ? c : null; };
    function resize(cell, startX) {
      const table = cell.closest('table'), first = table.querySelector('.dx-p'), tc = first && pmap.get(first).parentNode;
      if (!tc || tc.localName !== 'tc') return;
      const tbl = tc.parentNode.parentNode, rows = [...table.rows].filter((r) => !r.classList.contains('dx-gap'));
      const count = Math.max(...rows.map((r) => [...r.cells].reduce((n, c) => n + c.colSpan, 0)));
      const index = [...cell.parentNode.cells].slice(0, cell.cellIndex + 1).reduce((n, c) => n + c.colSpan, 0) - 1;
      let grid = kid(tbl, 'tblGrid');
      const old = grid ? kids(grid, 'gridCol').map((g) => +g.getAttributeNS(W, 'w') || 0) : [];
      const usable = old.length === count && old.every((w) => w > 0), total = usable ? old.reduce((a, b) => a + b) : count;
      const widths = Array.from({ length: count }, (_, i) => ((usable ? old[i] : 1) / total) * table.offsetWidth);
      const group = document.createElement('colgroup'), cols = widths.map(() => group.appendChild(document.createElement('col')));
      const show = (w) => { w.forEach((x, i) => { cols[i].style.width = x + 'px'; }); table.style.width = w.reduce((a, b) => a + b) + 'px'; };
      let next = widths;
      const move = (e) => {
        let d = Math.max(20 - widths[index], e.clientX - startX);
        if (index + 1 < count) d = Math.min(d, widths[index + 1] - 20);
        next = widths.map((w, i) => (i === index ? w + d : i === index + 1 ? w - d : w));
        show(next);
      };
      const up = (e) => {
        removeEventListener('pointermove', move); removeEventListener('pointerup', up);
        if (Math.abs(e.clientX - startX) < 2) { redraw(); return; }
        const tw = next.map((w) => Math.round(w * 15)), sum = tw.reduce((a, b) => a + b);
        let pr = kid(tbl, 'tblPr'); if (!pr) tbl.prepend(pr = make(tbl, 'tblPr'));
        if (!grid) pr.after(grid = make(tbl, 'tblGrid'));
        grid.replaceChildren(...tw.map((w) => make(tbl, 'gridCol', { w })));
        const put = (name, at, after) => { const x = make(tbl, name, at), was = kid(pr, name); if (was) was.replaceWith(x); else pr.insertBefore(x, [...pr.children].find((c) => after.includes(c.localName)) || null); };
        put('tblW', { w: sum, type: 'dxa' }, ['jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook']);
        put('tblLayout', { type: 'fixed' }, ['tblCellMar', 'tblLook']);
        for (const tr of kids(tbl, 'tr')) {
          let at = 0;
          for (const c of kids(tr, 'tc')) {
            let cp = kid(c, 'tcPr'); if (!cp) c.prepend(cp = make(tbl, 'tcPr'));
            const span = +val(kid(cp, 'gridSpan'), 'val') || 1, w = make(tbl, 'tcW', { w: tw.slice(at, at + span).reduce((a, b) => a + b, 0), type: 'dxa' }), was = kid(cp, 'tcW');
            if (was) was.replaceWith(w); else cp.prepend(w);
            at += span;
          }
        }
        redraw(); onChange();
      };
      table.querySelectorAll(':scope > colgroup').forEach((x) => x.remove()); table.prepend(group);
      table.style.tableLayout = 'fixed'; table.style.maxWidth = 'none'; show(widths);
      addEventListener('pointermove', move); addEventListener('pointerup', up);
    }
    page.addEventListener('pointermove', (e) => { page.style.cursor = !e.buttons && edgeCell(e) ? 'col-resize' : ''; page.classList.toggle('dx-resize', !e.buttons && !!edgeCell(e)); });
    page.addEventListener('pointerdown', (e) => {
      if (e.button !== 0 || e.pointerType === 'touch') return;
      const edge = edgeCell(e);
      if (edge) { e.preventDefault(); dropMulti(); resize(edge, e.clientX); return; }
      const from = e.target.closest('.dx-p') || e.target.closest('td')?.querySelector('.dx-p');
      dropMulti();
      if (!from) return;
      const move = (ev) => {
        const hit = document.elementFromPoint(ev.clientX, ev.clientY);
        const to = hit && page.contains(hit) && (hit.closest('.dx-p') || hit.closest('td')?.querySelector('.dx-p'));
        if (!to || (to === from && !multi)) return;
        multi = true; getSelection().removeAllRanges(); document.activeElement?.blur();
        sel = between(from, to); cur = sel[0] && sel[0].p; paintSel();
      };
      const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); if (multi) reflect(); };
      addEventListener('pointermove', move); addEventListener('pointerup', up);
    });
    document.addEventListener('keydown', (e) => {
      if (!multi || !page.isConnected || !page.offsetParent || /INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) return;
      if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); run(() => sel.forEach(({ p, a, b }) => { if (b > a) splice(p, a, b, ''); })); sel = sel.map((s) => ({ ...s, b: 0 })); }
      else if (e.key === 'Escape') dropMulti();
    }, { signal: life.signal });
    document.addEventListener('copy', (e) => {
      if (!multi || !page.isConnected || !page.offsetParent) return;
      e.preventDefault(); e.clipboardData.setData('text/plain', sel.map(({ p }) => textOf(p)).join('\n'));
    }, { signal: life.signal });

    document.addEventListener('keydown', (e) => {
      const k = String(e.key || '').toLowerCase();   // trình duyệt tự điền form phát keydown không có e.key
      if (!(e.ctrlKey || e.metaKey) || e.altKey || (k !== 'z' && k !== 'y') || !page.isConnected || !page.offsetParent || /INPUT|SELECT|TEXTAREA/.test(e.target.tagName)) return;
      e.preventDefault();
      travel(k === 'y' || e.shiftKey ? 'redo' : 'undo');
    }, { signal: life.signal });
    root.className = 'dx-edit';
    document.addEventListener('selectionchange', remember, { signal: life.signal });
    let wait = 0;
    page.addEventListener('input', () => { clearTimeout(wait); wait = setTimeout(paginate, 150); });   // gõ xong mới chia lại trang: file dài gõ không khựng
    page.addEventListener('keyup', (e) => { if (e.key === 'Enter' || e.key === 'Backspace') paginate(); });
    const sizer = new ResizeObserver(() => paginate()); sizer.observe(view);
    return { el: root, save, destroy: () => { life.abort(); sizer.disconnect(); } };   // đóng trình soạn: gỡ các sự kiện gắn ở document
  }
  window.QLWordUI = { wrap, decorate };
})();

/* Dựng .docx từ biểu mẫu HTML có sẵn (rỗng = trang trắng) để sửa được bằng trình soạn Word. */
window.QLWordUI.fromHtml = async function (html) {
  const host = document.createElement('div');
  host.className = 'preview';
  host.style.cssText = 'position:absolute;left:-10000px;top:0;width:642px';
  host.innerHTML = html; document.body.append(host);
  const esc = (s) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const inline = (n) => n.nodeType === 3 || (n.nodeType === 1 && /^(inline|inline-block)$/.test(getComputedStyle(n).display));
  const runs = (n) => {
    if (n.nodeName === 'BR') return '<w:r><w:br/></w:r>';
    if (n.nodeType !== 3) return [...n.childNodes].map(runs).join('');
    const t = n.textContent.replace(/\s+/g, ' ');
    if (!t) return '';
    const c = getComputedStyle(n.parentNode), sz = Math.round(parseFloat(c.fontSize) * 1.5);
    return `<w:r><w:rPr>${+c.fontWeight >= 600 ? '<w:b/>' : ''}${c.fontStyle === 'italic' ? '<w:i/>' : ''}<w:sz w:val="${sz}"/>${c.textDecorationLine.includes('underline') ? '<w:u w:val="single"/>' : ''}</w:rPr><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
  };
  const para = (nodes, owner) => {
    const body = nodes.map(runs).join('');
    if (!nodes.some((n) => n.textContent.trim())) return '';
    const jc = { center: 'center', right: 'right', justify: 'both' }[getComputedStyle(owner).textAlign];
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="60"/>${jc ? `<w:jc w:val="${jc}"/>` : ''}</w:pPr>${body}</w:p>`;
  };
  const table = (rows, lined) => {
    const xs = [...new Set(rows.flatMap((r) => r.flatMap((c) => [Math.round(c.offsetLeft / 4), Math.round((c.offsetLeft + c.offsetWidth) / 4)])))].sort((a, b) => a - b);
    if (xs.length < 2) return '';
    const tw = (a, b) => (xs[b] - xs[a]) * 60, edge = `w:val="${lined ? 'single' : 'nil'}" w:sz="4" w:color="auto"`;
    return `<w:tbl><w:tblPr><w:tblW w:w="${tw(0, xs.length - 1)}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((e) => `<w:${e} ${edge}/>`).join('')}</w:tblBorders></w:tblPr><w:tblGrid>${xs.slice(1).map((_, i) => `<w:gridCol w:w="${tw(i, i + 1)}"/>`).join('')}</w:tblGrid>`
      + rows.map((r) => '<w:tr>' + r.map((c) => {
        const a = xs.indexOf(Math.round(c.offsetLeft / 4)), b = xs.indexOf(Math.round((c.offsetLeft + c.offsetWidth) / 4));
        return `<w:tc><w:tcPr><w:tcW w:w="${tw(a, b)}" w:type="dxa"/>${b - a > 1 ? `<w:gridSpan w:val="${b - a}"/>` : ''}</w:tcPr>${walk(c) || '<w:p/>'}</w:tc>`;
      }).join('') + '</w:tr>').join('') + '</w:tbl><w:p/>';
  };
  function walk(el) {
    let out = '', group = [];
    const flush = () => { if (group.length) out += para(group, el); group = []; };
    for (const n of el.childNodes) {
      if (inline(n)) { group.push(n); continue; }
      if (n.nodeType !== 1) continue;
      flush();
      const s = getComputedStyle(n);
      if (s.display === 'none') continue;
      if (n.tagName === 'TABLE') out += table([...n.rows].map((r) => [...r.cells]), [...n.rows].some((r) => [...r.cells].some((c) => getComputedStyle(c).borderBottomStyle === 'solid' && getComputedStyle(c).borderLeftStyle === 'solid')));
      else if (/flex|grid/.test(s.display) && s.flexDirection !== 'column' && n.children.length > 1) out += table([[...n.children]], false);
      else out += walk(n);
    }
    flush();
    return out;
  }
  const xml = walk(host) || '<w:p/>';
  host.remove();
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', enc = new TextEncoder();
  const files = new Map(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    'word/document.xml': `<w:document ${ns}><w:body>${xml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  }).map(([k, v]) => [k, enc.encode(v)]));
  return (await window.QLDocx.zip(files)).arrayBuffer();
};
