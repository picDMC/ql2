/* Bảng tính kiểu Excel: 4 sheet (Thiết lập, Thông tin, Nghiệm thu vật liệu, Tiến độ), nhập Excel dự toán, xuất Word theo biểu mẫu liên kết. */
(function () {
  const R = window.Render;

  // [khóa, tiêu đề, rộng, màu tiêu đề (r đỏ, b xanh, p tím), kiểu (d ngày, t giờ, n số)]
  const TD = [['stt', 'STT', 48], ['thu_tu', 'Thứ tự', 48], ['ma', 'Mã công tác', 92], ['ten', 'Tên công tác', 300], ['ly_trinh', 'Lý trình cao độ', 90], ['lan', 'Lần thi công', 54], ['dv', 'Đơn vị', 54],
    ['kl', 'Khối lượng thanh toán', 88, 'r', 'n'], ['nhan_cong', 'Tổng nhân công', 58, 'b', 'n'], ['ngay_bd', 'Ngày bắt đầu thi công', 88, 'r', 'd'], ['ngay_kt', 'Ngày kết thúc thi công', 88, 'r', 'd'], ['so_ngay', 'Tổng ngày thực hiện', 70, 'b', 'n'],
    ['ngay_phieu', 'Ngày gửi phiếu yêu cầu', 88, 'p', 'd'], ['ngay_nt', 'Ngày nghiệm thu xây dựng', 88, 'p', 'd'], ['gio_nt', 'Giờ nghiệm thu xây dựng', 88, 'p', 't'], ['nhom', 'Nhóm mẫu biên bản xây dựng', 140, 'r'],
    ['ngay_truoc', 'Ngày biên bản trước khi thi công', 92, '', 'd'], ['gio_truoc', 'Giờ biên bản trước khi thi công', 92, '', 't'], ['ngay_trong', 'Ngày biên bản trong quá trình thi công', 92, '', 'd'], ['gio_trong', 'Giờ biên bản trong quá trình thi công', 92, '', 't'],
    ['ngay_ht', 'Ngày biên bản hoàn thiện sau thi công', 92, '', 'd'], ['gio_ht', 'Giờ biên bản hoàn thiện sau thi công', 92, '', 't'], ['ngay_kich_thuoc', 'Ngày cao độ kích thước hình học', 92, '', 'd'],
    ['ngay_lm', 'Ngày lấy mẫu thí nghiệm hiện trường', 92, '', 'd'], ['gio_lm', 'Giờ lấy mẫu thí nghiệm hiện trường', 92, '', 't'], ['ngay_vk', 'Ngày tháo dỡ ván khuôn', 88, 'b', 'd'], ['gio_vk', 'Giờ tháo dỡ ván khuôn', 88, 'b', 't'],
    ['may', 'Máy thi công', 110, 'p'], ['ngay_nghi', 'Số ngày nghỉ không thi công', 72, 'b', 'n'], ['ten_tt', 'Tên công tác thực tế theo công tác thi công', 140], ['ngay_ntx', 'Số ngày nghiệm thu', 72, 'b', 'n']];
  const VL = [['stt', 'STT', 48], ['ma', 'Mã vật liệu', 92], ['ten', 'Tên vật liệu', 300], ['nguon', 'Nguồn gốc, nhà sản xuất', 170], ['dv', 'Đơn vị', 60], ['kl', 'Khối lượng', 90, 'r', 'n'], ['ly_trinh', 'Vị trí sử dụng', 130],
    ['so_mau', 'Số lượng mẫu', 80, '', 'n'], ['ngay_phieu', 'Ngày gửi phiếu yêu cầu', 90, 'p', 'd'], ['ngay_nt', 'Ngày nghiệm thu vật liệu', 90, 'p', 'd'], ['gio_nt', 'Giờ nghiệm thu vật liệu', 90, 'p', 't'],
    ['ngay_lm', 'Ngày lấy mẫu', 90, '', 'd'], ['gio_lm', 'Giờ lấy mẫu', 80, '', 't']];
  const COLS = { td: TD, vl: VL };
  const ROWKEY = { td: 'tiendo', vl: 'vatlieu' };
  const SHEETS = [['thietlap', 'Thiết lập'], ['thongtin', 'Thông tin'], ['vl', 'Nghiệm thu vật liệu'], ['td', 'Tiến độ']];
  const INFO = [['du_an', 'Tên dự án (in trên biên bản)'], ['dia_diem', 'Địa điểm xây dựng'], ['goi_thau', 'Gói thầu'], ['hang_muc', 'Hạng mục chính'], ['tinh_thanh', 'Tỉnh/thành (ghi ở ngày lập)'],
    ['chu_dau_tu', 'Chủ đầu tư'], ['tvqlda', 'Tư vấn quản lý dự án'], ['tvgs', 'Tư vấn giám sát'], ['tvtk', 'Tư vấn thiết kế'], ['nttc', 'Nhà thầu thi công'], ['nttc_lien_danh', 'Thành viên liên danh'],
    ['hop_dong_so', 'Số hợp đồng thi công'], ['hop_dong_ngay', 'Ngày ký hợp đồng', 'd'], ['don_vi_thi_nghiem', 'Đơn vị thí nghiệm']];
  const DEFAULT_LINKS = { PYC: { td: 'ngay_phieu' }, 'BBNT-CV': { td: 'ngay_nt' }, 'BBNT-VL-A': { vl: 'ngay_nt' }, 'BBLM-VL': { vl: 'ngay_lm' } };

  // ---------- định dạng giá trị ----------
  const p2 = (n) => String(n).padStart(2, '0');
  const isoOf = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? `${y}-${p2(m)}-${p2(d)}` : ''; };
  function parseValue(type, raw) {
    const s = String(raw == null ? '' : raw).replace(/\r/g, '').trim();
    if (!s) return '';
    if (type === 'd') {
      let m = /^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2}|\d{4}))?$/.exec(s);
      if (m) { const y = m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : new Date().getFullYear(); return isoOf(y, +m[2], +m[1]) || s; }
      m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
      if (m) return isoOf(+m[1], +m[2], +m[3]) || s;
      if (/^\d{5}$/.test(s)) return new Date(Date.UTC(1899, 11, 30) + +s * 864e5).toISOString().slice(0, 10);
    }
    if (type === 't') {
      const m = /^(\d{1,2})\s*(?:[:hg]\s*(\d{1,2})?)?$/i.exec(s);
      if (m && +m[1] < 24 && +(m[2] || 0) < 60) return `${p2(+m[1])}:${p2(+(m[2] || 0))}`;
    }
    return s;
  }
  function show(type, v) {
    if (v == null || v === '') return '';
    if (type === 'd') { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v); if (m) return `${m[3]}/${m[2]}/${m[1]}`; }
    return String(v);
  }
  const isHeading = (r) => String(r.ma || '').trim().toUpperCase() === 'HM';
  function derive(r) {
    const a = Date.parse(r.ngay_bd), b = Date.parse(r.ngay_kt);
    if (/^\d{4}-/.test(r.ngay_bd || '') && /^\d{4}-/.test(r.ngay_kt || '') && b >= a) r.so_ngay = String(Math.round((b - a) / 864e5) + 1 - (parseInt(r.ngay_nghi, 10) || 0));
  }

  // ---------- dựng biên bản từ một dòng ----------
  function docFromRow(tpl, row, sheet, dateKey, proj, number) {
    const data = R.defaultData(tpl, proj), f = data.f;
    const name = row.ten_tt || row.ten || '';
    const work = name + (row.ly_trinh ? ' – ' + row.ly_trinh : '');
    const sample = tpl.code.startsWith('BBLM');
    const day = (sample ? row.ngay_lm : row.ngay_nt) || '', time = (sample ? row.gio_lm : row.gio_nt) || '';
    const put = (k, v) => { if (k in f && v) f[k] = v; };
    put('ngay_lap', row[dateKey]);
    ['cong_viec_nghiem_thu', 'ten_cong_viec', 'doi_tuong_nghiem_thu'].forEach((k) => put(k, work));
    put('ten_vat_lieu', name); put('doi_tuong_lay_mau', work); put('vi_tri', row.ly_trinh);
    put('ngay_bat_dau', day); put('gio_bat_dau', time);
    if (/^\d{4}-/.test(day) && /^\d\d:/.test(time)) put('tg_bat_dau', `${day}T${time}`);
    if (sheet === 'vl') {
      if (data.t.danh_muc_vl) data.t.danh_muc_vl = [tpl.code === 'BBNT-VL-A' ? ['1', name, row.nguon || ''] : ['1', [name, row.nguon].filter(Boolean).join(', '), '']];
      if (data.t.mau) data.t.mau = [['1', name, row.so_mau || '', '']];
    }
    return { template_code: tpl.code, number, data };
  }

  // ---------- trang bảng tính ----------
  async function page(ctx, proj) {
    const { h, api, toast, fail, CAT, root, slug } = ctx;
    const canEdit = proj.party !== 'xem', owner = proj.party === 'quan_tri';
    const templates = CAT.templates.filter((t) => t.kind !== 'chi_muc_danh_muc');
    const saved = proj.data.bang || {};
    const bang = { v: saved.v || 0, tiendo: saved.tiendo || [], vatlieu: saved.vatlieu || [], links: saved.links || JSON.parse(JSON.stringify(DEFAULT_LINKS)) };
    let current = sessionStorage.getItem('sheet:' + proj.id) || 'td';
    let dirty = false, timer = null, chain = Promise.resolve(), blocked = false, infoDirty = false;

    const badge = h('span', { class: 'save saved', role: 'status' }, canEdit ? 'Đã lưu' : 'Chỉ đọc');
    const setBadge = (cls, txt) => { badge.className = 'save ' + cls; badge.textContent = txt; };
    function changed(info) {
      if (info) infoDirty = true; else dirty = true;
      setBadge('saving', 'Chờ lưu…'); clearTimeout(timer); timer = setTimeout(save, 1200);
    }
    function save() {
      clearTimeout(timer);
      chain = chain.then(async () => {
        if (blocked || (!dirty && !infoDirty)) return;
        const doBang = dirty, doInfo = infoDirty;
        dirty = infoDirty = false; setBadge('saving', 'Đang lưu…');
        try {
          if (doBang) bang.v = (await api('PUT', `/projects/${proj.id}/sheets`, { version: bang.v, bang })).version;
          if (doInfo) await api('PUT', `/projects/${proj.id}`, { name: proj.name, data: proj.data });
          if (!dirty && !infoDirty) setBadge('saved', 'Đã lưu ' + new Date().toLocaleTimeString('vi-VN'));
        } catch (e) {
          dirty = dirty || doBang; infoDirty = infoDirty || doInfo;
          if (e.status === 409) { blocked = true; setBadge('fail', 'Người khác vừa sửa: tải lại trang'); }
          else { setBadge('fail', 'Chưa lưu được'); timer = setTimeout(save, 5000); }
          fail(e);
        }
      });
      return chain;
    }
    const onUnload = (e) => { if (dirty || infoDirty) { e.preventDefault(); e.returnValue = ''; } };
    window.addEventListener('beforeunload', onUnload);

    const stage = h('div', { class: 'xl-stage' });
    const tabs = h('nav', { class: 'xl-tabs', role: 'tablist' });
    let grid = null;

    function draw() {
      if (grid) grid.destroy();
      grid = null;
      tabs.replaceChildren(SHEETS.map(([k, l]) => h('button', { type: 'button', role: 'tab', 'aria-selected': String(k === current), class: k === current ? 'on' : '', on: { click: () => { current = k; try { sessionStorage.setItem('sheet:' + proj.id, k); } catch (e) { /* bỏ qua */ } draw(); } } }, l)));
      if (COLS[current]) { grid = makeGrid(current); stage.replaceChildren(grid.el); }
      else stage.replaceChildren(current === 'thongtin' ? infoSheet() : linkSheet());
    }

    // ----- Thông tin -----
    function infoSheet() {
      return h('div', { class: 'xl-scroll' }, h('table', { class: 'xl-form' },
        h('tr', {}, h('th', {}, 'Mục'), h('th', {}, 'Nội dung')),
        INFO.map(([k, label, type]) => h('tr', {}, h('td', {}, label), h('td', {}, h('input', { type: type === 'd' ? 'date' : 'text', value: proj.data[k] || '', disabled: !owner, 'aria-label': label, on: { input: (e) => { proj.data[k] = e.target.value; changed(true); } } }))))),
        h('p', { class: 'xl-note' }, owner ? 'Người ký biên bản khai báo ở ' : 'Chỉ Quản trị dự án được sửa sheet này. Người ký xem ở ', h('a', { href: `#/p/${proj.id}/settings` }, 'Thông tin dự án'), '.'));
    }

    // ----- Thiết lập: biểu mẫu liên kết -----
    function linkSheet() {
      const cell = (code, sheet) => {
        const dates = COLS[sheet].filter((c) => c[4] === 'd');
        const cur = (bang.links[code] || {})[sheet] || '';
        const sel = h('select', { disabled: !canEdit || !cur, 'aria-label': 'Cột ngày lập', on: { change: (e) => { bang.links[code][sheet] = e.target.value; changed(); } } },
          [h('option', { value: '' }, ''), ...dates.map((c) => h('option', { value: c[0], selected: c[0] === cur }, c[1]))]);
        const chk = h('input', { type: 'checkbox', checked: !!cur, disabled: !canEdit, 'aria-label': 'Liên kết ' + code, on: { change: (e) => {
          const l = bang.links[code] || (bang.links[code] = {});
          if (e.target.checked) l[sheet] = sel.value || (dates.some((c) => c[0] === 'ngay_nt') ? 'ngay_nt' : dates[0][0]); else delete l[sheet];
          sel.disabled = !e.target.checked; if (e.target.checked) sel.value = l[sheet]; changed();
        } } });
        return [h('td', { class: 'mid' }, chk), h('td', {}, sel)];
      };
      return h('div', { class: 'xl-scroll' }, h('table', { class: 'xl-form links' },
        h('tr', {}, ['Mã biểu', 'Tên biểu mẫu', 'Link Tiến độ', 'Ngày lập lấy từ cột', 'Link vật liệu', 'Ngày lập lấy từ cột'].map((t) => h('th', {}, t))),
        templates.map((t) => h('tr', {}, h('td', {}, t.code), h('td', {}, t.name), cell(t.code, 'td'), cell(t.code, 'vl')))),
        h('p', { class: 'xl-note' }, 'Xuất Word tạo mọi biểu mẫu được tick cho từng dòng đã chọn.'));
    }

    // ----- lưới kiểu Excel (Tiến độ, Vật liệu) -----
    function makeGrid(sheet) {
      const cols = COLS[sheet], rows = bang[ROWKEY[sheet]];
      const MIN = 30, checked = new Set(), filters = {}, undo = [];
      let anchor = { r: 0, c: 0 }, focus = { r: 0, c: 0 }, menu = null, dragging = false, view = [];
      const blank = (row) => !row || !cols.some(([k]) => row[k]);
      const table = h('table', { class: 'xl', 'aria-label': 'Bảng dữ liệu' });
      const px = h('input', { type: 'text', class: 'xl-px', autocomplete: 'off', 'aria-label': 'Ô đang chọn' });
      const scroll = h('div', { class: 'xl-scroll rel' }, table, px);
      let editing = false;
      const snapshot = () => { undo.push(JSON.stringify(rows)); if (undo.length > 50) undo.shift(); };
      const restore = (s) => { rows.splice(0, rows.length, ...JSON.parse(s)); };
      const td = (r, c) => table.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
      const closeMenu = () => { if (menu) menu.remove(); menu = null; };
      const passes = (row) => Object.entries(filters).every(([k, set]) => !set.has(show((cols.find((c) => c[0] === k) || [])[4], row && row[k])));

      function render() {
        const top = scroll.scrollTop, left = scroll.scrollLeft;
        const filtering = Object.keys(filters).length > 0;
        const total = filtering ? rows.length : Math.max(MIN, rows.length + 10);
        view = [];
        for (let i = 0; i < total; i++) if (!filtering || (rows[i] && passes(rows[i]))) view.push(i);
        const width = 44 + cols.reduce((a, c) => a + c[2], 0);
        const colEls = [h('col', { style: 'width:44px' }), cols.map((c) => h('col', { style: `width:${c[2]}px` }))];
        const allBox = h('input', { type: 'checkbox', 'aria-label': 'Chọn tất cả', checked: view.some((i) => !blank(rows[i])) && view.every((i) => blank(rows[i]) || checked.has(rows[i])), on: { change: (e) => { view.forEach((i) => { if (!blank(rows[i])) e.target.checked ? checked.add(rows[i]) : checked.delete(rows[i]); }); render(); } } });
        const head = h('tr', { class: 'head' }, h('th', {}, 'Chọn', h('br'), allBox), cols.map((c, ci) => h('th', { class: c[3] || '' }, c[1], h('span', { class: 'rz', on: { mousedown: (e) => resize(e, ci) } }))));
        const frow = h('tr', { class: 'filt' }, h('th', {}), cols.map((c) => h('th', {}, h('button', { type: 'button', class: filters[c[0]] ? 'on' : '', 'aria-label': 'Lọc ' + c[1], on: { click: (e) => filterMenu(e, c) } }, '▼'))));
        const body = view.map((i) => {
          const row = rows[i];
          return h('tr', { class: row && isHeading(row) ? 'hm' : '' },
            h('td', { class: 'sel' }, h('input', { type: 'checkbox', 'aria-label': 'Chọn dòng ' + (i + 1), checked: !!row && checked.has(row), disabled: blank(row), on: { change: (e) => (e.target.checked ? checked.add(row) : checked.delete(row)) } })),
            cols.map((c, ci) => h('td', { 'data-r': i, 'data-c': ci, class: c[4] ? 'num' : '' }, row ? show(c[4], row[c[0]]) : '')));
        });
        table.style.width = width + 'px';
        table.replaceChildren(h('colgroup', {}, colEls), h('thead', {}, head, frow), h('tbody', {}, body));
        scroll.scrollTop = top; scroll.scrollLeft = left;
        paint();
      }
      function resize(e, ci) {
        e.preventDefault();
        const x = e.clientX, w = cols[ci][2], colEl = table.querySelectorAll('col')[ci + 1];
        const move = (ev) => { cols[ci][2] = Math.max(36, w + ev.clientX - x); colEl.style.width = cols[ci][2] + 'px'; table.style.width = 44 + cols.reduce((a, c) => a + c[2], 0) + 'px'; };
        const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); };
        document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
      }
      function box() {
        const a = view.indexOf(anchor.r), b = view.indexOf(focus.r);
        return { rs: view.slice(Math.min(a, b), Math.max(a, b) + 1), c1: Math.min(anchor.c, focus.c), c2: Math.max(anchor.c, focus.c) };
      }
      function paint() {
        table.querySelectorAll('td.in,td.cur').forEach((x) => x.classList.remove('in', 'cur'));
        if (!view.includes(anchor.r)) anchor = { r: view[0] || 0, c: anchor.c };
        if (!view.includes(focus.r)) focus = { ...anchor };
        const b = box();
        b.rs.forEach((r) => { for (let c = b.c1; c <= b.c2; c++) { const x = td(r, c); if (x) x.classList.add('in'); } });
        const x = td(focus.r, focus.c); if (x) { x.classList.add('cur'); place(x); }
      }
      function place(x) {
        px.style.left = x.offsetLeft + 'px'; px.style.top = x.offsetTop + 'px';
        px.style.width = (editing ? x.offsetWidth : 1) + 'px'; px.style.height = (editing ? x.offsetHeight : 1) + 'px';
      }
      function go(r, c, extend) {
        focus = { r, c }; if (!extend) anchor = { r, c };
        paint();
        const x = td(r, c); if (x) x.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      function step(dr, dc, extend) {
        const i = Math.min(view.length - 1, Math.max(0, view.indexOf(focus.r) + dr));
        go(view[i], Math.min(cols.length - 1, Math.max(0, focus.c + dc)), extend);
      }
      function write(r, c, raw) {
        const [k, , , , type] = cols[c];
        const v = parseValue(type, raw);
        if (!rows[r] && !v) return;
        while (rows.length <= r) rows.push({});
        if (v) rows[r][k] = v; else delete rows[r][k];
        derive(rows[r]);
      }
      function commit() { // gọi sau mỗi đợt sửa
        while (rows.length && blank(rows[rows.length - 1])) rows.pop();
        changed(); render();
      }
      function edit(initial) {
        if (!canEdit || editing) return;
        const { r, c } = focus, cell = td(r, c); if (!cell) return;
        const old = show(cols[c][4], rows[r] && rows[r][cols[c][0]]);
        editing = true; px.dataset.old = old; px.dataset.r = r; px.dataset.c = c;
        px.value = initial != null ? initial : old; px.classList.add('on'); place(cell); px.focus();
        if (initial == null) px.select();
      }
      function endEdit(save) {
        if (!editing) return;
        editing = false; px.classList.remove('on');
        const r = +px.dataset.r, c = +px.dataset.c, v = px.value; px.value = '';
        if (save && v !== px.dataset.old) { snapshot(); write(r, c, v); commit(); } else paint();
        px.focus({ preventScroll: true });
      }
      function clearSel() {
        if (!canEdit) return;
        const b = box(); snapshot();
        b.rs.forEach((r) => { if (rows[r]) for (let c = b.c1; c <= b.c2; c++) write(r, c, ''); });
        commit();
      }
      function copyText() { const b = box(); return b.rs.map((r) => { const out = []; for (let c = b.c1; c <= b.c2; c++) out.push(show(cols[c][4], rows[r] && rows[r][cols[c][0]]).replace(/[\t\n]/g, ' ')); return out.join('\t'); }).join('\n'); }
      function paste(text) {
        if (!canEdit) return;
        const lines = text.replace(/\r/g, '').replace(/\n$/, '').split('\n'), b = box(), start = view.indexOf(b.rs[0]);
        snapshot();
        lines.forEach((line, i) => {
          const r = view[start + i] != null ? view[start + i] : view[view.length - 1] + (start + i - view.length + 1);
          line.split('\t').forEach((v, j) => { if (b.c1 + j < cols.length) write(r, b.c1 + j, v); });
        });
        commit();
      }
      function insertRows() { const b = box(); if (!canEdit || b.rs[0] >= rows.length) return; snapshot(); rows.splice(b.rs[0], 0, ...b.rs.map(() => ({}))); commit(); }
      function deleteRows() { if (!canEdit) return; const b = box(); snapshot(); [...b.rs].reverse().forEach((r) => { if (r < rows.length) rows.splice(r, 1); }); commit(); }

      table.addEventListener('mousedown', (e) => {
        const x = e.target.closest('td[data-c]'); if (!x) return;
        endEdit(true);
        if (e.button === 2 && x.classList.contains('in')) return;
        e.preventDefault(); px.focus({ preventScroll: true });
        dragging = e.button === 0; go(+x.dataset.r, +x.dataset.c, e.shiftKey);
      });
      table.addEventListener('mouseover', (e) => { const x = dragging && e.target.closest('td[data-c]'); if (x) go(+x.dataset.r, +x.dataset.c, true); });
      const stopDrag = () => (dragging = false);
      document.addEventListener('mouseup', stopDrag);
      document.addEventListener('mousedown', closeMenu);
      table.addEventListener('dblclick', (e) => { if (e.target.closest('td[data-c]')) edit(); });
      px.addEventListener('keydown', (e) => {
        if (editing) {
          if (e.isComposing) return;
          const mv = { Enter: [e.shiftKey ? -1 : 1, 0], Tab: [0, e.shiftKey ? -1 : 1], ArrowUp: [-1, 0], ArrowDown: [1, 0] }[e.key];
          if (e.key === 'Escape') { e.preventDefault(); editing && (px.value = px.dataset.old, endEdit(false)); }
          else if (mv) { e.preventDefault(); endEdit(true); step(...mv); }
          return;
        }
        const move = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1] }[e.key];
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); if (canEdit && undo.length) { restore(undo.pop()); checked.clear(); commit(); } }
        else if (e.ctrlKey || e.metaKey) return;
        else if (move) { e.preventDefault(); step(move[0], move[1], e.shiftKey && e.key.startsWith('Arrow')); }
        else if (e.key === 'F2') { e.preventDefault(); edit(); }
        else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clearSel(); }
        else if (e.key === 'Insert') { e.preventDefault(); insertRows(); }
        else if ((e.key.length === 1 || e.key === 'Process' || e.key === 'Dead') && !e.altKey && canEdit) {
          const cell = td(focus.r, focus.c); if (!cell) return;
          editing = true; px.dataset.old = show(cols[focus.c][4], rows[focus.r] && rows[focus.r][cols[focus.c][0]]); px.dataset.r = focus.r; px.dataset.c = focus.c;
          px.value = ''; px.classList.add('on'); place(cell);       // ký tự đang gõ rơi thẳng vào ô này (không đổi focus, nên gõ Telex không mất chữ)
        }
      });
      px.addEventListener('input', () => {   // chữ vào mà không qua keydown (bàn phím điện thoại, bộ gõ): vẫn mở ô để sửa
        if (editing || !canEdit || !px.value) return;
        const cell = td(focus.r, focus.c); if (!cell) { px.value = ''; return; }
        editing = true; px.dataset.old = show(cols[focus.c][4], rows[focus.r] && rows[focus.r][cols[focus.c][0]]); px.dataset.r = focus.r; px.dataset.c = focus.c;
        px.classList.add('on'); place(cell); px.setSelectionRange(px.value.length, px.value.length);
      });
      px.addEventListener('blur', () => { if (editing) endEdit(true); });
      px.addEventListener('copy', (e) => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyText()); });
      px.addEventListener('cut', (e) => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyText()); clearSel(); });
      px.addEventListener('paste', (e) => { if (editing) return; e.preventDefault(); paste(e.clipboardData.getData('text/plain')); });

      function popup(x, y, ...kids) {
        closeMenu();
        menu = h('div', { class: 'xl-menu', on: { mousedown: (e) => e.stopPropagation() } }, kids);
        document.body.append(menu);
        menu.style.left = Math.max(4, Math.min(x, innerWidth - menu.offsetWidth - 4)) + 'px';
        menu.style.top = Math.max(4, Math.min(y, innerHeight - menu.offsetHeight - 4)) + 'px';
      }
      table.addEventListener('contextmenu', (e) => {
        if (!canEdit || !e.target.closest('td[data-c]')) return;
        e.preventDefault();
        const item = (label, fn) => h('button', { type: 'button', on: { click: () => { closeMenu(); fn(); px.focus({ preventScroll: true }); } } }, label);
        popup(e.clientX, e.clientY, item('Chèn hàng', insertRows), item('Xóa hàng', deleteRows), item('Xóa nội dung', clearSel));
      });
      function filterMenu(e, col) {
        const [k, , , , type] = col;
        const values = [...new Set(rows.filter((r) => !blank(r)).map((r) => show(type, r[k])))].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        const hidden = new Set(filters[k] || []);
        const boxes = values.map((v) => { const i = h('input', { type: 'checkbox', checked: !hidden.has(v) }); return { v, i, el: h('label', {}, i, ' ', v || '(Trống)') }; });
        const q = h('input', { type: 'text', placeholder: 'Tìm…', on: { input: () => boxes.forEach((b) => { b.el.hidden = !b.v.toLowerCase().includes(q.value.toLowerCase()); }) } });
        const all = h('input', { type: 'checkbox', checked: !hidden.size, on: { change: () => boxes.forEach((b) => { if (!b.el.hidden) b.i.checked = all.checked; }) } });
        const rect = e.target.getBoundingClientRect();
        popup(rect.left, rect.bottom, q, h('label', {}, all, ' (Chọn tất cả)'), h('div', { class: 'vals' }, boxes.map((b) => b.el)),
          h('div', { class: 'acts' }, h('button', { type: 'button', class: 'btn sm', on: { click: () => {
            const off = boxes.filter((b) => !b.i.checked || b.el.hidden && q.value).map((b) => b.v);
            if (off.length) filters[k] = new Set(off); else delete filters[k];
            checked.clear(); closeMenu(); render();
          } } }, 'Lọc'), h('button', { type: 'button', class: 'btn alt sm', on: { click: () => { delete filters[k]; closeMenu(); render(); } } }, 'Bỏ lọc')));
      }

      render(); setTimeout(() => px.focus({ preventScroll: true }));
      return {
        el: scroll,
        selected: () => rows.filter((r) => checked.has(r) && !isHeading(r)),
        add(list, replace) {
          snapshot();
          if (replace) rows.splice(0, rows.length);
          rows.push(...list); checked.clear(); commit();
        },
        destroy() { endEdit(true); closeMenu(); document.removeEventListener('mouseup', stopDrag); document.removeEventListener('mousedown', closeMenu); },
      };
    }

    // ----- Nhập Excel dự toán -----
    const fileIn = h('input', { type: 'file', accept: '.xlsx,.xlsm,.xls,.csv', hidden: true, on: { change: async () => {
      const file = fileIn.files[0]; fileIn.value = ''; if (!file) return;
      try { await importDialog(await window.DtioExcel.open(file)); } catch (e) { fail(e); }
    } } });
    async function importDialog(wb) {
      const target = current;
      const FIELDS = [['ma', 'Mã', /mã/], ['ten', 'Tên', /tên|danh mục|nội dung|diễn giải/], ['dv', 'Đơn vị', /đơn vị|đvt/], ['kl', 'Khối lượng', /khối lượng|số lượng/]];
      const want = target === 'vl' ? /vật liệu|vật tư/i : /công trình|dự toán|tiên lượng|khối lượng|tiến độ/i;
      let sh, header = 0, map = {};
      const sheetSel = h('select', {}, wb.names.map((n, i) => h('option', { value: i }, n)));
      sheetSel.value = String(Math.max(0, wb.names.findIndex((n) => want.test(n.normalize('NFC')))));
      const startIn = h('input', { type: 'number', min: 1 }), colBox = h('div', { class: 'grid2' }), prev = h('div', { class: 'gridedit' });
      const tcvn = h('input', { type: 'checkbox' }), replace = h('input', { type: 'checkbox' });
      const text = (c) => { if (!c || c.v == null) return ''; if (typeof c.v === 'number') return String(Math.round(c.v * 1e6) / 1e6).replace('.', ','); const s = String(c.v).trim(); return tcvn.checked ? window.DtioExcel.tcvn3(s) : s; };
      const read = () => {
        const out = []; let noQty = 0;
        for (let r = Math.max(0, (+startIn.value || 1) - 1); r < sh.nrows; r++) {
          const row = sh.rows[r]; if (!row) continue;
          const o = {};
          FIELDS.forEach(([k]) => { if (map[k] >= 0) { const v = text(row[map[k]]); if (v) o[k] = v; } });
          if (!o.ten) continue;
          if (/^\(?\d+\)?$/.test(o.ten)) continue;          // dòng đánh số cột
          if (/^(hạng mục|hm)([\s:.\-]|$)/i.test(o.ten.normalize('NFC'))) { out.push({ ma: 'HM', ten: o.ten }); continue; }
          if (!o.ma && !o.dv) continue;                        // diễn giải, tiêu đề, tổng cộng
          if (!o.kl) noQty++;
          out.push(o);
        }
        let n = 0; out.forEach((o) => { if (!isHeading(o)) o.stt = String(++n); });
        return { out, n, noQty };
      };
      const info = h('p', { class: 'muted small' });
      const preview = () => {
        const { out, n, noQty } = read();
        info.textContent = `${n} dòng sẽ được nhập.` + (noQty ? ` ${noQty} dòng trống khối lượng (nếu file có công thức: mở bằng Excel, lưu lại rồi nhập).` : '');
        prev.replaceChildren(h('table', {}, h('tr', {}, FIELDS.map((f) => h('th', {}, f[1]))), out.slice(0, 6).map((o) => h('tr', {}, FIELDS.map((f) => h('td', { class: 'crit' }, o[f[0]] || ''))))));
      };
      const load = async () => {
        sh = await wb.load(+sheetSel.value);
        let best = 0; header = -1; map = {};
        for (let r = 0; r < Math.min(sh.nrows, 30); r++) {
          const found = {};
          (sh.rows[r] || []).forEach((c, i) => { const s = text(c).normalize('NFC').toLowerCase(); const f = s && FIELDS.find(([k, , re]) => !(k in found) && re.test(s)); if (f) found[f[0]] = i; });
          if (Object.keys(found).length > best) { best = Object.keys(found).length; header = r; map = found; }
        }
        startIn.value = header + 2;
        const letters = (i) => (i >= 26 ? letters(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + (i % 26));
        colBox.replaceChildren(FIELDS.map(([k, label]) => {
          const s = h('select', { on: { change: () => { map[k] = +s.value; preview(); } } }, h('option', { value: -1 }, '(không nhập)'),
            Array.from({ length: sh.ncols }, (_, i) => h('option', { value: i }, `Cột ${letters(i)} ${text((sh.rows[header] || [])[i]).slice(0, 30)}`)));
          s.value = String(k in map ? map[k] : -1);
          return h('div', { class: 'fld' }, h('label', {}, label), s);
        }));
        preview();
      };
      sheetSel.addEventListener('change', () => load().catch(fail));
      startIn.addEventListener('input', preview); tcvn.addEventListener('change', preview);
      const dlg = h('dialog', { class: 'xl-dialog' },
        h('h3', {}, 'Nhập Excel vào sheet ' + SHEETS.find((s) => s[0] === target)[1]),
        h('div', { class: 'grid2' }, h('div', { class: 'fld' }, h('label', {}, 'Sheet trong file'), sheetSel), h('div', { class: 'fld' }, h('label', {}, 'Dữ liệu từ dòng'), startIn)),
        colBox, h('div', { class: 'opts' }, h('label', {}, replace, 'Thay dữ liệu đang có'), h('label', {}, tcvn, 'File dùng font TCVN3')), info, prev,
        h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => dlg.close() } }, 'Hủy'),
          h('button', { type: 'button', class: 'btn', on: { click: () => { const { out } = read(); if (!out.length) return toast('Không có dòng nào để nhập. Kiểm tra lại cột đã chọn.', true); dlg.close(); grid.add(out, replace.checked); toast(`Đã nhập ${out.length} dòng.`); } } }, 'Nhập')));
      dlg.addEventListener('close', () => dlg.remove());
      await load();
      document.body.append(dlg); dlg.showModal();
    }

    // ----- Xuất Word -----
    function exportWord() {
      const sheet = current, list = grid.selected();
      if (!list.length) return toast('Tick cột "Chọn" ở ít nhất một dòng (không tính dòng hạng mục).', true);
      const linked = templates.filter((t) => (bang.links[t.code] || {})[sheet]);
      if (!linked.length) return toast('Chưa có biểu mẫu nào được link. Vào sheet Thiết lập để chọn.', true);
      const html = list.map((row, i) => linked.map((t) => R.renderDoc(t, docFromRow(t, row, sheet, bang.links[t.code][sheet], proj, row.stt || String(i + 1)), proj, CAT)).join('\n')).join('\n');
      window.QLWord.save(html, `${slug(proj.name)}-${sheet === 'vl' ? 'vat-lieu' : 'tien-do'}-${new Date().toISOString().slice(0, 10)}.doc`);
      toast(`Đã xuất ${list.length * linked.length} biên bản.`);
    }

    const importBtn = h('button', { type: 'button', class: 'xl-cmd', on: { click: () => fileIn.click() } }, 'Nhập excel');
    const wordBtn = h('button', { type: 'button', class: 'xl-cmd', on: { click: exportWord } }, 'Xuất Word');
    const drawAll = () => { draw(); importBtn.hidden = !grid || !canEdit; wordBtn.hidden = !grid; };
    tabs.addEventListener('click', () => { importBtn.hidden = !grid || !canEdit; wordBtn.hidden = !grid; });
    root.replaceChildren(h('div', { class: 'xl-page' },
      h('header', { class: 'xl-top' }, importBtn, wordBtn, fileIn, h('b', { class: 'name' }, proj.name), badge,
        h('nav', {}, [['docs', 'Biên bản'], ['print', 'In hàng loạt'], ['members', 'Thành viên'], ['settings', 'Thông tin dự án']].map(([k, l]) => h('a', { href: `#/p/${proj.id}/${k}` }, l)), h('a', { href: '#/projects' }, 'Dự án'))),
      stage, tabs));
    drawAll();

    return async () => { if (grid) grid.destroy(); window.removeEventListener('beforeunload', onUnload); await save(); };
  }

  window.QLSheets = { page, parseValue, docFromRow };
})();
