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

  function wrap({ xml, page, render, pmap, onChange, save }) {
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
        let n = 0, force = false;
        for (const x of blocks) {
          const top = x.getBoundingClientRect().top - page.getBoundingClientRect().top, h = x.offsetHeight, start = n * (G.h + GAP) + G.t, end = start + G.h - G.t - G.b;
          const p = pmap.get(x), brk = p && !!kid(kid(p, 'pPr'), 'pageBreakBefore');
          if ((force || brk || top + h > end) && top > start + 1) {
            const push = (++n) * (G.h + GAP) + G.t - top;
            if (x.tagName === 'TR') { const g = document.createElement('tr'); g.className = 'dx-gap'; g.style.height = push + 'px'; x.before(g); } else x.style.marginTop = push + 'px';
          }
          force = !!p && [...p.getElementsByTagNameNS(W, 'br')].some((b) => b.getAttributeNS(W, 'type') === 'page');
        }
        sheets.replaceChildren(...Array.from({ length: n + 1 }, (_, i) => { const s = document.createElement('i'); s.style.cssText = `top:${i * (G.h + GAP)}px;height:${G.h}px`; s.dataset.n = `Trang ${i + 1}/${n + 1}`; return s; }));
        paper.style.height = (n + 1) * (G.h + GAP) + 'px';
      });
    }

    let sel = [], cur = null;
    const offset = (el, node, at) => { const r = document.createRange(); r.selectNodeContents(el); r.setEnd(node, at); return r.toString().length; };
    function remember() {
      const s = getSelection(); if (!s.rangeCount || !page.contains(s.anchorNode)) return;
      const range = s.getRangeAt(0);
      sel = [...page.querySelectorAll('.dx-p')].filter((e) => range.intersectsNode(e)).map((e) => ({ p: pmap.get(e), a: e.contains(range.startContainer) ? offset(e, range.startContainer, range.startOffset) : 0, b: e.contains(range.endContainer) ? offset(e, range.endContainer, range.endOffset) : e.textContent.length }));
      if (sel[0]) cur = sel[0].p;
    }
    const undo = [];
    const redraw = () => { render(); paginate(); };
    const run = (fn) => { if (!sel.length) return; undo.push([...body.children].map((c) => c.cloneNode(true))); if (undo.length > 30) undo.shift(); fn(); redraw(); onChange(); };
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
    const btn = (text, title, fn) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = text; b.title = title; b.onmousedown = (e) => e.preventDefault(); b.onclick = fn; bar.append(b); return b; };
    const pick = (label, items, fn) => { const s = document.createElement('select'); s.title = label; s.append(new Option(label, ''), ...items.map((x) => new Option(...[].concat(x)))); s.onchange = () => { if (s.value) fn(s.value); s.value = ''; }; bar.append(s); };
    const color = (title, v, fn) => { const l = document.createElement('label'), i = document.createElement('input'); i.type = 'color'; i.value = v; i.onchange = () => fn(i.value.slice(1)); l.title = title; l.append(title, i); bar.append(l); };
    pick('Phông', ['Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Verdana', 'Cambria'], (f) => rp('rFonts', { ascii: f, hAnsi: f, cs: f, eastAsia: f }));
    pick('Cỡ', [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28, 36].map(String), (v) => rp('sz', { val: v * 2 }));
    btn('A↑', 'Tăng cỡ chữ', () => size(2)); btn('A↓', 'Giảm cỡ chữ', () => size(-2));
    btn('B', 'Đậm', () => toggle('b')); btn('I', 'Nghiêng', () => toggle('i')); btn('U', 'Gạch chân', () => toggle('u', { val: 'single' })); btn('S̶', 'Gạch ngang', () => toggle('strike'));
    color('Màu chữ', '#c00000', (c) => rp('color', { val: c }));
    pick('Tô sáng', [['Vàng', 'yellow'], ['Xanh lá', 'green'], ['Xanh lơ', 'cyan'], ['Bỏ', 'none']], (v) => rp('highlight', { val: v }));
    color('Nền', '#ffff00', (c) => rp('shd', { val: 'clear', color: 'auto', fill: c }));
    pick('Đổi hoa/thường', [['IN HOA', 'u'], ['chữ thường', 'l'], ['Hoa Đầu Từ', 't']], recase);
    btn('⌫ Định dạng', 'Xóa định dạng', clear);
    btn('⇤', 'Giảm thụt lề', () => indent(-567)); btn('⇥', 'Tăng thụt lề', () => indent(567));
    [['Trái', 'left'], ['Giữa', 'center'], ['Phải', 'right'], ['Đều', 'both']].forEach(([t, v]) => btn(t, 'Căn ' + t, () => pp('jc', { val: v })));
    pick('Giãn dòng', ['1', '1.15', '1.5', '2'], (v) => pp('spacing', { line: Math.round(v * 240), lineRule: 'auto' }));
    btn('⊞ Bảng', 'Chèn bảng', newTable);
    pick('Sửa bảng', [['Thêm dòng', 'r+'], ['Xóa dòng', 'r-'], ['Thêm cột', 'c+'], ['Xóa cột', 'c-'], ['Xóa bảng', 't-']], (k) => table(({ tr, tbl, i }) => {
      const rows = kids(tbl, 'tr'), grid = kid(tbl, 'tblGrid');
      if (k === 'r+') { const n = tr.cloneNode(false); kids(tr, 'tc').forEach((c) => n.append(blank(c))); tr.after(n); }
      else if (k === 'r-' && rows.length > 1) tr.remove();
      else if (k === 'c+') { rows.forEach((r) => { const c = kids(r, 'tc')[i]; if (c) c.after(blank(c)); }); const g = grid && kids(grid, 'gridCol')[i]; if (g) g.after(g.cloneNode()); }
      else if (k === 'c-' && kids(tr, 'tc').length > 1) { rows.forEach((r) => { const c = kids(r, 'tc')[i]; if (c) c.remove(); }); const g = grid && kids(grid, 'gridCol')[i]; if (g) g.remove(); }
      else if (k === 't-') { if (tbl.parentNode.localName === 'tc') tbl.parentNode.append(make(tbl, 'p')); tbl.remove(); }
    }));
    pick('Viền', [['Có viền', 'single'], ['Không viền', 'nil']], borders);
    pick('Căn ô', ['top', 'center', 'bottom'].map((v, i) => [['Trên', 'Giữa', 'Dưới'][i], v]), (v) => table(({ tc }) => set(tc, 'tcPr', 'vAlign', { val: v })));
    btn('↶', 'Hoàn tác lệnh định dạng', () => { const s = undo.pop(); if (!s) return; body.replaceChildren(...s); sel = []; redraw(); onChange(); });

    const style = document.createElement('style');
    style.textContent = '.dx-tools{position:sticky;top:0;z-index:5;display:flex;flex-wrap:wrap;gap:2px;padding:4px;background:#eef6ff;color:#111}.dx-tools button,.dx-tools select,.dx-tools label{font:13px sans-serif;height:28px;max-width:130px;color:#111;background:#fff;border:1px solid #cbd5e1;border-radius:3px}.dx-tools input{width:24px;height:20px;border:0;padding:0;vertical-align:middle}.dx-view{overflow:auto;background:#e5e7eb;padding:8px}.dx-ruler{height:18px;margin:0 auto 6px;font:10px/18px sans-serif;color:#555;position:relative}.dx-ruler span{position:absolute}.dx-paper{position:relative;margin:auto}.dx-paper>div>i{position:absolute;left:0;right:0;background:#fff;box-shadow:0 0 4px #0004}.dx-paper>div>i:after{content:attr(data-n);position:absolute;right:8px;bottom:6px;font:11px sans-serif;color:#888}.dx-paper .dx-page{position:relative;box-sizing:border-box;margin:0;background:none;box-shadow:none;border:0;max-width:none;min-height:0;color:#000}.dx-gap{border:0!important}';
    ruler.className = 'dx-ruler'; ruler.style.width = G.w + 'px';
    ruler.style.background = `linear-gradient(90deg,#ccc ${G.l}px,#fff ${G.l}px ${G.w - G.r}px,#ccc ${G.w - G.r}px)`;
    for (let i = 0, cm = 1440 / 15 / 2.54; i * cm < G.w; i++) { const s = document.createElement('span'); s.textContent = Math.abs(Math.round(i - G.l / cm)); s.style.left = i * cm + 'px'; ruler.append(s); }
    const view = document.createElement('div'), root = document.createElement('div');
    view.className = 'dx-view'; paper.className = 'dx-paper'; paper.style.width = G.w + 'px';
    paper.append(sheets, page); view.append(ruler, paper); root.append(style, bar, view);
    document.addEventListener('selectionchange', remember);
    page.addEventListener('input', paginate);
    page.addEventListener('keyup', (e) => { if (e.key === 'Enter' || e.key === 'Backspace') paginate(); });
    new ResizeObserver(() => paginate()).observe(view);
    return { el: root, save };
  }
  window.QLWordUI = { wrap, decorate };
})();
