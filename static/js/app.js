/* Giao diện chính: đăng nhập, dự án, trình soạn biên bản tự lưu, in hàng loạt, quản trị người dùng. */
(function () {
  const R = window.Render;
  const root = document.getElementById('app');
  const printRoot = document.getElementById('printRoot');
  let ME = null, CAT = null, cleanup = null;
  const PARTIES = ['quan_tri', 'cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn', 'xem'];

  // append/replaceChildren gốc in mảng và null thành chữ ("null", "[object ...]"); ở đây trải phẳng mảng và bỏ null/false.
  for (const m of ['append', 'replaceChildren']) {
    const orig = Element.prototype[m];
    Element.prototype[m] = function (...c) { return orig.apply(this, c.flat(Infinity).filter((x) => x != null && x !== false)); };
  }

  // ---------- tiện ích ----------
  function h(tag, attrs, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v == null || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'html') el.innerHTML = v;
      else if (k === 'on') for (const [ev, fn] of Object.entries(v)) el.addEventListener(ev, fn);
      else if (['value', 'checked', 'disabled', 'selected'].includes(k)) el[k] = v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    const add = (c) => { if (c == null || c === false) return; if (Array.isArray(c)) c.forEach(add); else el.append(c.nodeType ? c : document.createTextNode(c)); };
    kids.forEach(add);
    return el;
  }
  const API = (window.QLCL_API_BASE || '').replace(/\/+$/, '');
  const Auth = window.QLAuth;
  function deviceId() {   // mã ngẫu nhiên của trình duyệt này, để liệt kê "Các thiết bị của tôi"
    try {
      let c = localStorage.getItem('qlcl_cid') || '';
      if (!/^[A-Za-z0-9_-]{8,64}$/.test(c)) { const a = new Uint8Array(12); crypto.getRandomValues(a); c = Array.from(a, (x) => x.toString(16).padStart(2, '0')).join(''); localStorage.setItem('qlcl_cid', c); }
      return c;
    } catch (e) { return ''; }
  }
  async function call(method, url, body, token) {
    const headers = { 'Content-Type': 'application/json' };
    if (token) { headers.Authorization = 'Bearer ' + token; const d = deviceId(); if (d) headers['X-Device-Id'] = d; }
    const opts = { method, headers, body: body ? JSON.stringify(body) : undefined };
    // Máy chủ free đang thức dậy hoặc mạng chập chờn: chỉ tự thử lại lệnh đọc (GET), tránh ghi trùng.
    const waits = method === 'GET' ? [2000, 5000, 10000, 15000, 20000, 30000] : [];   // ~80 giây: đủ để máy chủ free thức dậy
    for (let i = 0; ; i++) {
      try { return await fetch(API + '/api' + url, method === 'GET' && AbortSignal.timeout ? { ...opts, signal: AbortSignal.timeout(30000) } : opts); }
      catch (e) {
        if (i >= waits.length) {
          // no-cors vẫn tới được máy chủ => không phải do mạng/đang ngủ mà bị chặn (CORS) hoặc dịch vụ API đang lỗi
          const alive = await fetch(API + '/api/ping', { mode: 'no-cors', cache: 'no-store' }).then(() => true, () => false);
          throw new Error(alive ? `Máy chủ API (${API}) có phản hồi nhưng trình duyệt không đọc được. Quản trị kiểm tra: ${API}/api/health, và biến FRONTEND_URL phải có ${location.origin}.`
            : `Không kết nối được máy chủ API (${API || location.origin}). Đợi khoảng 1 phút rồi thử lại.`);
        }
        await new Promise((ok) => setTimeout(ok, waits[i]));
      }
    }
  }
  const isGuest = () => !Auth.session();
  // Hạn mức gói: máy chủ gửi kèm hồ sơ (/auth/me) theo biến môi trường; đây là giá trị mặc định khi chưa có
  let limits = { free_projects: 2, free_exports: 3, free_pages: 10, free_members: 2, pro_members: 20, free_devices: 1, pro_devices: 2 };
  const lim = () => Object.assign(limits, ME && ME.limits);
  const devs = (n) => (n > 0 ? String(n) : 'Không giới hạn');
  // Quản trị dự án (và admin hệ thống) được sửa; vai trò khác chỉ xem/bình luận. ownsCur đặt khi mở dự án/biên bản.
  let ownsCur = false;
  const canWrite = () => !!ME && (!!ME.guest || ME.role === 'admin' || ownsCur);
  // Mọi tài khoản (kể cả Free) thấy đủ nút Nhập Excel, Xuất Word; Free vẫn bị giới hạn số dự án, lượt xuất/in và số trang. Quản trị hệ thống (người dùng, dự án người khác) vẫn chỉ admin.
  // Khách (chưa đăng nhập) thấy đủ nút như admin, bấm vào thì nhắc đăng nhập.
  const needLogin = () => loginPage('Bạn cần đăng nhập mới sử dụng được đầy đủ tất cả các chức năng.');
  // Lấy 1 lượt xuất/in rồi cắt theo giới hạn bản quyền. Trả null nếu không được xuất.
  // Khách: chỉ xem và in thử (10 biên bản đầu, đóng dấu chìm), không xuất file.
  const WATERMARK = '<div class="wm" aria-hidden="true">BẢN DÙNG THỬ · HSCL.IO.VN</div>';
  async function takeExport(html) {
    try {
      if (ME.guest) { toast('Bản in thử có đóng dấu chìm. Đăng nhập để in bản sạch.'); return QLWord.limit(html, 10).html + WATERMARK; }
      const s = await api('POST', '/export-slot'), r = QLWord.limit(html, s.max_pages);
      if (s.max_pages) toast(`Bản miễn phí: ${r.cut ? `chỉ xuất ${s.max_pages}/${r.total} biên bản đầu, ` : ''}còn ${s.left} lượt hôm nay.`);
      return r.html;
    } catch (e) { fail(e); return null; }
  }
  const printLimited = async (html) => { const x = await takeExport(html); if (x == null) return; printRoot.innerHTML = x; window.print(); };
  // Xuất Word cho danh sách [{tpl, doc}]: biểu mẫu nào dự án đã tải mẫu riêng thì điền vào mẫu (.docx), còn lại dùng mẫu có sẵn (.doc)
  const FILE_NAMES = { PYC: 'phieu-yeu-cau', 'BBNT-CV': 'nghiem-thu-cong-viec', 'BBLM-VL': 'lay-mau', 'BBNT-VL-A': 'nghiem-thu' };
  // 5 file hồ sơ: các biểu mẫu cùng nhóm nằm chung một file (mẫu Word tải lên riêng thì tách file theo từng mẫu)
  const FILE_GROUPS = { PYC: '2-nghiem-thu-xay-dung', 'BBNT-CV': '2-nghiem-thu-xay-dung', 'BBLM-BT': '3-vat-lieu-hien-truong', 'BBLM-VL': '4-vat-lieu-dau-vao', 'BBNT-VL-A': '4-vat-lieu-dau-vao', 'MAU-NKTC': '5-nhat-ky-thi-cong',
    'NK-CKN-01': 'coc-00-nhat-ky', 'NT-CKN-01': 'coc-01-khoan-tao-lo', 'NT-CKN-02': 'coc-02-dung-dich-khoan', 'NT-CKN-03': 'coc-03-ve-sinh-day', 'NT-CKN-04': 'coc-04-long-thep', 'NT-CKN-05': 'coc-05-truoc-khi-do-be-tong', 'NT-CKN-06': 'coc-06-do-be-tong', 'NT-CKN-07': 'coc-07-hoan-thanh',
    'TN-CKN-01': 'coc-08-nen-mau', 'TN-CKN-02': 'coc-09-sieu-am', 'TN-CKN-03': 'coc-10-thu-tai', 'TH-CKN-01': 'coc-11-tong-hop', 'PL-CKN-QUYMO': 'coc-12-danh-sach', 'HS-CKN-01': 'coc-13-danh-muc-ho-so' };
  const fileOf = (code) => [FILE_GROUPS[code], FILE_NAMES[code]].filter(Boolean).join('-') || code;
  async function exportDocs(proj, items, base, toc, slot) {
    if (ME.guest) { needLogin(); return false; }
    try {
      const own = proj.draft ? [] : await api('GET', `/projects/${proj.id}/templates`);
      const has = new Set(own.map((x) => x.code));
      const html = (list) => list.map((x) => R.renderRed(x.tpl, x.doc, proj, CAT)).join('\n');
      const files = {};   // tải mẫu trước khi trừ lượt xuất
      for (const code of new Set(items.map((x) => x.tpl.code))) if (has.has(code)) files[code] = QLDocx.fromB64((await api('GET', `/projects/${proj.id}/templates/${code}`)).content);
        else if (QLDocx.BUILTIN[code]) files[code] = await QLDocx.builtin(code);
      // Dựng xong file rồi mới trừ lượt: mẫu Word lỗi thì không mất lượt xuất
      const make = async (max) => {
        const list = max ? items.slice(0, max) : items, out = new Map();
        const doc = (body) => new Blob(['\ufeff', QLWord.build(body)], { type: 'application/msword' });
        if (toc) out.set(base + '-1-list-ho-so-nghiem-thu.doc', doc(toc));
        for (const code of Object.keys(files)) {
          const mine = list.filter((x) => x.tpl.code === code);
          for (const file of new Set(mine.map((x) => x.file || ''))) {   // file: xếp riêng (mỗi cọc khoan nhồi một file)
            const group = mine.filter((x) => (x.file || '') === file).map((x) => ({ number: x.doc.number, data: { ...x.doc.data, cols: { ...Object.fromEntries((x.tpl.tables || []).map((t) => [t.id, t.columns])), ...x.doc.data.cols } } }));
            out.set(`${base}-${file ? file + '-' : ''}${fileOf(code)}.docx`, (await QLDocx.fill(files[code], R, proj.data, group)).blob);
          }
        }
        const plain = list.filter((x) => !has.has(x.tpl.code) && !files[x.tpl.code] && x.tpl.code !== skip);
        const nameOf = (x) => x.file || FILE_GROUPS[x.tpl.code] || x.tpl.code;
        for (const name of new Set(plain.map(nameOf))) out.set(`${base}-${name}.doc`, doc(html(plain.filter((x) => nameOf(x) === name))));   // mỗi nhóm 1 file
        if (!out.size) return null;
        if (out.size === 1) { const [[name, blob]] = out; return { name, blob, n: list.length }; }
        const parts = new Map();   // nhiều file: gói zip để trình duyệt không chặn tải
        for (const [name, blob] of out) parts.set(name, new Uint8Array(await blob.arrayBuffer()));
        return { name: base + '.zip', blob: await QLDocx.zip(parts), n: list.length };
      };
      let skip = '';   // nhật ký lỗi thì vẫn xuất các file còn lại
      if (has.has('MAU-NKTC') && files['MAU-NKTC']) try { files['MAU-NKTC'] = await QLDocx.pages(files['MAU-NKTC'], 6, 7); }   // nhật ký: chỉ lặp trang 6–7
      catch (e) { fail(e); skip = 'MAU-NKTC'; delete files[skip]; }
      const cap = slot ? slot.max_pages : ME.role === 'admin' || ME.pro ? null : lim().free_pages;
      let made = await make(cap);
      if (!made) return false;
      const s = slot || await api('POST', '/export-slot');   // slot: máy chủ đã trừ lượt khi trả dữ liệu in
      if (s.max_pages && made.n > s.max_pages) made = await make(s.max_pages);   // hạn mức vừa đổi (hết hạn Pro)
      const total = slot ? slot.total : items.length;
      if (s.max_pages) toast(`Bản miễn phí: ${made.n < total ? `chỉ xuất ${made.n}/${total} biên bản đầu, ` : ''}còn ${s.left} lượt hôm nay.`);
      QLDocx.download(made.blob, made.name);
      return true;
    } catch (e) { fail(e); return false; }
  }
  // ---------- bộ nhớ đệm: bấm là hiện ngay, dữ liệu mới tải ngầm ----------
  const STORE = 'qlcl_cache';   // hồ sơ + danh sách dự án của lần trước, để mở web là thấy ngay
  const SNAP = 'qlcl_snap';     // bản chụp dự án mở gần nhất: hiện ngay (chỉ đọc) trong lúc máy chủ đang thức dậy
  const snapHead = (id) => `${uidNow()} ${id}\n`;   // dòng đầu: người dùng + dự án; phần sau: nguyên văn JSON (khỏi mã hóa 2 lần)
  function readSnap(id) {
    try { const s = localStorage.getItem(SNAP) || '', head = snapHead(id); return s.startsWith(head) ? JSON.parse(s.slice(head.length)) : null; } catch (e) { return null; }
  }
  function writeSnap(id, text) { if (!uidNow()) return; try { localStorage.setItem(SNAP, snapHead(id) + text); } catch (e) { /* đầy/bị chặn */ } }
  const dropSnap = () => { try { localStorage.removeItem(SNAP); } catch (e) { /* bị chặn */ } };
  const cache = new Map();      // url -> { t: lúc tải, p: Promise<chuỗi JSON> }
  let cacheUid = '';
  const uidNow = () => { const s = Auth.session(); return (s && s.user && s.user.id) || ''; };
  const isList = (url) => url === '/projects' || url === '/users' || /^\/projects\/[^/?]+\/(documents|members)$/.test(url);
  // Thời gian được dùng lại (ms). Dự án/biên bản đang sửa chỉ giữ ngắn; in, bình luận, thiết bị luôn tải mới.
  const ttl = (url) => (isList(url) ? 300000 : /^\/projects\/[^/?]+$/.test(url) ? 30000 : /^\/documents\/[^/?]+\?include=project$/.test(url) ? 10000 : 0);
  function readStore() { try { return JSON.parse(localStorage.getItem(STORE) || 'null'); } catch (e) { return null; } }
  function writeStore(patch) {
    const uid = uidNow(); if (!uid) return;
    const old = readStore();
    try { localStorage.setItem(STORE, JSON.stringify({ ...(old && old.uid === uid ? old : {}), uid, ...patch })); } catch (e) { /* bị chặn/đầy */ }
  }
  function dropCache(all) {
    cache.clear();
    try {
      if (all) { dropSnap(); return localStorage.removeItem(STORE); }
      const s = readStore(); if (s && s.projects) { delete s.projects; localStorage.setItem(STORE, JSON.stringify(s)); }
    } catch (e) { /* bị chặn */ }
  }
  function load(url, quiet) {
    const entry = { t: Date.now() };
    entry.p = send('GET', url, undefined, quiet, true).then((text) => {
      if (url === '/projects' && cache.get(url) === entry) writeStore({ projects: text });
      const m = /^\/projects\/([^/?]+)$/.exec(url);
      if (m && cache.get(url) === entry) setTimeout(() => { if (cache.get(url) === entry) writeSnap(m[1], text); }, 500);   // ghi sau khi trang đã hiện
      return text;
    });
    cache.set(url, entry);
    entry.p.catch(() => { if (cache.get(url) === entry) cache.delete(url); });
    return entry.p;
  }
  // Chỉ vẽ lại khi không làm mất thao tác đang dở của người dùng
  function redraw() {
    const a = document.activeElement;
    if (!/^#\/((projects|users|account)|p\/[^/]+\/(docs|members))$/.test(location.hash)) return;
    if (document.querySelector('dialog[open], .acct-menu') || (a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName))) return;
    if ([...root.querySelectorAll('input[type=text], input[type=email]')].some((i) => i.value)) return;
    route();
  }
  async function revalidate(url, hit) {
    if (hit.busy) return;
    hit.busy = true;
    try {
      const old = await hit.p, text = await send('GET', url, undefined, true, true);
      if (cache.get(url) !== hit) return;   // đã có lệnh ghi trong lúc chờ: bỏ kết quả cũ
      cache.set(url, { t: Date.now(), p: Promise.resolve(text) });
      if (url === '/projects') writeStore({ projects: text });
      if (text !== old) redraw();
    } catch (e) { if (cache.get(url) === hit) cache.delete(url); }
  }
  async function api(method, url, body) {
    if (isGuest()) return QLLocal.handle(method, url, body);   // chế độ dùng thử: không cần máy chủ
    if (cacheUid !== uidNow()) { cache.clear(); cacheUid = uidNow(); }
    if (method !== 'GET') {
      if (url === '/export-slot') return send(method, url, body);   // không đổi dữ liệu dự án
      const bang = /^(\/projects\/[^/]+)\/sheets$/.exec(url);   // tự lưu bảng tính: chỉ dự án đó cũ đi, thành viên/biên bản vẫn dùng lại được
      const drop = bang ? () => { cache.delete(bang[1]); cache.delete('/projects'); } : dropCache;
      drop();
      try { return await send(method, url, body); } finally { drop(); }
    }
    const max = ttl(url);
    if (!max) return send(method, url, body);
    const hit = cache.get(url);
    if (!hit || Date.now() - hit.t >= max) return JSON.parse(await load(url));
    const text = await hit.p;
    if (isList(url) && Date.now() - hit.t > 3000) revalidate(url, hit);
    return JSON.parse(text);
  }
  const prefetch = (url) => { if (!isGuest() && cacheUid === uidNow() && !cache.has(url)) load(url, true).catch(() => {}); };   // tải trước, ngầm
  // Thanh chạy trên đỉnh trang: bấm là thấy phản hồi ngay khi còn phải chờ máy chủ
  let pending = 0;
  const busy = (d) => { pending += d; document.documentElement.classList.toggle('busy', pending > 0); };
  async function send(method, url, body, quiet, asText) {
    if (!quiet) busy(1);
    try { return await request(method, url, body, asText); } finally { if (!quiet) busy(-1); }
  }
  async function request(method, url, body, asText) {   // asText: trả nguyên chuỗi JSON để cất bộ nhớ đệm, khỏi phân tích rồi đóng gói lại
    let r = await call(method, url, body, await Auth.token());
    if (r.status === 401) { const t = await Auth.refresh(); if (t) r = await call(method, url, body, t); }   // token hết hạn: làm mới rồi thử lại 1 lần
    if (asText && r.ok) return r.text();
    let j = null; try { j = await r.json(); } catch { /* không có thân JSON */ }
    if (r.status === 401) { ME = null; dropCache(true); await Auth.signOut(); location.hash = '#/login'; route(); }
    if (j && j.code === 'device') deviceDialog(j.error);
    if (!r.ok) { const e = new Error((j && (j.error || j.detail)) || 'Có lỗi xảy ra.'); e.status = r.status; e.body = j; throw e; }
    return j;
  }
  // Máy khác vừa đăng nhập nên máy này bị ngắt: phần đang sửa vẫn còn trên màn hình, bấm "Dùng tiếp" là lưu tiếp được
  function deviceDialog(text) {
    if (document.querySelector('dialog.device-dlg')) return;
    const d = h('dialog', { class: 'xl-dialog name-dlg device-dlg' }, h('h3', {}, 'Đang dùng ở thiết bị khác'),
      h('p', {}, text), h('p', { class: 'muted small' }, 'Phần chưa lưu vẫn còn trên màn hình. Nếu không phải bạn đăng nhập, hãy đổi mật khẩu.'),
      h('div', { class: 'bar' }, h('button', { type: 'button', class: 'btn', on: { click: async () => {
        try { await send('POST', '/my-devices/use-here'); d.close(); if (canWrite() && document.querySelector('.xl-page, .editor-head')) window.dispatchEvent(new Event('ql-resume')); else route(); } catch (e) { fail(e); }
      } } }, 'Dùng tiếp trên máy này'), h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Để sau')));
    d.addEventListener('close', () => d.remove());
    document.body.append(d); d.showModal();
  }
  const kicked = (e) => !!(e.body && e.body.code === 'device');
  // Tải file có kèm token (liên kết <a href> thường không gửi được header Authorization)
  async function download(url) {
    const j = await api(isGuest() ? 'GET' : 'POST', url);
    const a = h('a', { href: URL.createObjectURL(new Blob([JSON.stringify(j, null, 2)], { type: 'application/json' })), download: `sao-luu-${j.project.id.slice(0, 8)}-${j.exported_at.slice(0, 10)}.json` });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    if (j.max_pages) toast(`Bản miễn phí: ${j.truncated ? `bản sao lưu chỉ gồm ${j.documents.length}/${j.total_documents} biên bản, ` : ''}còn ${j.left} lượt hôm nay.`, j.truncated);
  }
  function toast(msg, bad) {
    const t = h('div', { class: 'toast' + (bad ? ' bad' : ''), role: 'status' }, msg);
    ([...document.querySelectorAll('dialog:modal')].pop() || document.body).append(t); setTimeout(() => t.remove(), bad ? 6000 : 3000);
  }
  const fail = (e) => { if (!kicked(e)) toast(e.message, true); };   // bị ngắt do máy khác: đã có hộp thoại riêng
  const fmtTime = (iso) => (iso ? new Date(iso).toLocaleString('vi-VN') : '');
  const tplByCode = (c) => CAT.templates.find((t) => t.code === c);
  const partyName = (p) => R.PARTY[p] || p;
  const slug = (t) => String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/gi, 'd').replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40) || 'ho-so';

  const blankProject = () => ({ du_an: '', dia_diem: '', goi_thau: '', hang_muc: '', tinh_thanh: '', chu_dau_tu: '', tvqlda: '', tvgs: '', tvtk: '', nttc: '', nttc_lien_danh: '',
    hop_dong_so: '', hop_dong_ngay: '', don_vi_thi_nghiem: '', coc_tong_so: '', coc_duong_kinh: '', coc_chieu_dai: '', coc_thi_nghiem: '', coc_dai_tra: '', nhan_su: [] });

  // Dữ liệu mẫu điền sẵn khi mở lần đầu và khi tạo dự án mới (ngày tính theo giờ máy người dùng)
  const SAMPLE_DAYS = 60;
  function sampleProject() {
    const now = new Date(), pad = (n) => String(n).padStart(2, '0');
    const iso = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
    const today = iso(now), end = iso(new Date(now.getFullYear(), now.getMonth(), now.getDate() + SAMPLE_DAYS));
    return { ...blankProject(), du_an: 'Dự án mới', dia_diem: 'Đà Nẵng', goi_thau: 'Gói Thầu thi công', hang_muc: 'Hạng mục thi công', tinh_thanh: 'Đà Nẵng',
      chu_dau_tu: 'Tên chủ đầu tư', tvqlda: 'Tên Tư vấn quản lý dự án', tvgs: 'Tên Tư vấn giám sát', tvtk: 'Tên Tư vấn thiết kế', nttc: 'Tên nhà thầu thi công',
      hop_dong_so: 'Số hợp đồng', hop_dong_ngay: today, don_vi_thi_nghiem: 'Tên Đơn vị thí nghiệm',
      tien_do_tc: { '': { bd: today, kt: end } },
      // mỗi bên 2 người = số dòng mặc định ở mục Thành phần ký biên bản; người thứ 2 được tích "Ký"
      nhan_su: ['cdt', 'tvgs', 'nttc', 'tvtk', 'tvqlda', 'tn'].flatMap((party) => [false, true].map((ky) => ({ party, ho_ten: 'Nguyễn Văn A', chuc_vu: 'Chức vụ A', ky }))) };
  }

  // Tiêu đề tab trình duyệt: "Tên dự án - Hồ sơ chất lượng IO"
  const APP_TITLE = 'Hồ sơ chất lượng IO';
  const setTitle = (name) => { document.title = name ? `${name} - ${APP_TITLE}` : APP_TITLE; };

  // ---------- cụm nút góc phải: sáng/tối · đám mây · tài khoản ----------
  const svg = (d) => `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
  const IC_MOON = svg('<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>');
  const IC_SUN = svg('<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>');
  const IC_CLOUD = svg('<path d="M17.5 19H7a5 5 0 1 1 .9-9.9 6 6 0 0 1 11.6 1.6A4.2 4.2 0 0 1 17.5 19z"/><path d="m9 14 2 2 4-4"/>');
  const IC_USER = svg('<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>');
  const isDark = () => document.documentElement.dataset.theme === 'dark';
  const setTheme = (t) => { document.documentElement.dataset.theme = t; try { localStorage.setItem('qlcl_theme', t); } catch (e) { /* bị chặn */ } };
  try { if (localStorage.getItem('qlcl_theme') === 'dark') document.documentElement.dataset.theme = 'dark'; } catch (e) { /* bỏ qua */ }
  function themeBtn() {
    const b = h('button', { type: 'button', class: 'hd-ic', title: 'Giao diện sáng/tối', 'aria-label': 'Giao diện sáng/tối', html: isDark() ? IC_SUN : IC_MOON,
      on: { click: () => { setTheme(isDark() ? 'light' : 'dark'); b.innerHTML = isDark() ? IC_SUN : IC_MOON; } } });
    return b;
  }
  function userBox() {
    const guest = !!ME.guest, admin = ME.role === 'admin';
    return h('button', { type: 'button', class: 'hd-user', 'data-acct': '1', 'aria-haspopup': guest ? null : 'menu', title: guest ? 'Đăng nhập' : 'Tài khoản',
      on: { click: (e) => { if (guest) { closeAcct(); location.hash = '#/login'; } else acctMenu(e.currentTarget); } } },
      h('span', { class: 'hd-btn' + (admin || ME.pro ? ' pro' : ''), html: IC_USER + `<b>${guest ? 'Đăng nhập' : admin || ME.pro ? 'PRO' : 'FREE'}</b>` }),
      guest ? null : h('small', {}, ME.email));
  }

  // ---------- khung trang ----------
  function shell(content, active) {
    const guest = !!ME.guest;
    root.replaceChildren(
      h('header', { class: 'top' },
        h('div', { class: 'hd-tools' }, themeBtn(),
          h('span', { class: 'hd-ic cloud', title: guest ? 'Đang lưu trên trình duyệt này' : 'Lưu trên đám mây', html: IC_CLOUD }), userBox())),
      guest ? h('div', { class: 'trial' }, 'Đang dùng thử (tối đa 2 dự án, chỉ xem và in thử 10 biên bản có đóng dấu chìm, chưa xuất được file): dữ liệu lưu ngay trên trình duyệt này (xóa dữ liệu duyệt web là mất). Muốn lưu đám mây, làm việc nhiều người và phân vai trò: ',
        h('a', { href: '#/login' }, 'đăng nhập / đăng ký'), '. ', h('a', { href: '#/account', on: { click: (e) => { e.preventDefault(); promoModal(); } } }, 'Xem bảng giá'), '.') : null,
      h('main', { class: 'wrap' }, content));
  }

  // ---------- menu khi bấm vào tên người dùng ----------
  function closeAcct() { document.querySelectorAll('.acct-menu').forEach((m) => m.remove()); document.querySelectorAll('[data-acct]').forEach((b) => b.setAttribute('aria-expanded', 'false')); document.removeEventListener('mousedown', acctOutside, true); }
  function acctOutside(e) { if (!e.target.closest('.acct-menu,[data-acct]')) closeAcct(); }
  function modal(title, ...kids) {
    const d = h('dialog', { class: 'xl-dialog' }, h('h3', {}, title), ...kids,
      h('div', { class: 'bar' }, h('span', { class: 'grow' }), h('button', { type: 'button', class: 'btn alt', on: { click: () => d.close() } }, 'Đóng')));
    d.addEventListener('close', () => d.remove());
    d.addEventListener('mousedown', (e) => { if (e.target !== d || d.querySelector('input[type=text]')) return; const r = d.getBoundingClientRect(); if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) d.close(); });
    document.body.append(d); d.showModal(); return d;
  }
  async function signOutNow() {
    // Lưu nốt phần đang sửa trước khi đăng xuất; bản nháp chưa đặt tên thì hỏi lại vì đăng xuất là xóa
    const done = cleanup; cleanup = null;
    if (done) toast('Đang lưu trước khi đăng xuất…');
    const left = done ? await done() : false, d = readDraft(), b = (d && d.data && d.data.bang) || {};
    const ask = left ? 'Còn thay đổi chưa gửi được lên máy chủ (mất mạng hoặc trùng chỗ sửa).\nPhần này được giữ tạm trên máy này và tự khôi phục khi bạn đăng nhập lại bằng đúng tài khoản này.\n\nVẫn đăng xuất?'
      : ['vatlieu', 'tiendo', 'vldv', 'coc'].some((k) => (b[k] || []).length) ? 'Bản nháp chưa bấm Lưu sẽ bị xóa khi đăng xuất. Vẫn đăng xuất?' : '';
    if (ask && !confirm(ask)) return route();
    window.QLSheets.stopSaving();
    await api('DELETE', '/my-devices/current').catch(() => {}); dropCache(true); clearDraft(); await Auth.signOut(); ME = null; location.hash = '#/projects'; route(); }
  function accountModal() {
    const admin = ME.role === 'admin', pro = admin || !!ME.pro;
    const words = String(ME.name || ME.email || '?').trim().split(/\s+/);
    const initials = (words.length > 1 ? words[0][0] + words[words.length - 1][0] : words[0].slice(0, 2)).toUpperCase();
    const row = (k, v) => h('div', { class: 'acct-row' }, h('span', {}, k), h('b', {}, v));
    const plan = pro ? [row('Gói', 'Bản quyền Pro'), row('Hiệu lực đến', !admin && ME.pro_until ? new Date(ME.pro_until).toLocaleDateString('vi-VN') : 'Không thời hạn'), ...(admin ? [row('Giới hạn', 'Không giới hạn')] : [row('Dự án, xuất/in', 'Không giới hạn'), row('Thành viên', `Tối đa ${lim().pro_members}/dự án`), row('Thiết bị cùng lúc', devs(lim().pro_devices))])]
        : [row('Gói', 'Miễn phí'), row('Dự án', `Tối đa ${lim().free_projects}`), row('Xuất/in', `${lim().free_exports} lần/ngày, ${lim().free_pages} biên bản/lần`), row('Thành viên', `Tối đa ${lim().free_members}/dự án`), row('Thiết bị cùng lúc', devs(lim().free_devices))];
    const d = modal('Tài khoản', h('div', { class: 'acct-body' },
      h('div', { class: 'acct-user' }, h('span', { class: 'acct-ava', 'aria-hidden': 'true' }, initials),
        h('div', { class: 'acct-info' }, h('b', {}, ME.name), h('span', { class: 'muted small' }, ME.email), h('span', { class: 'tag' }, admin ? 'Quản trị hệ thống' : 'Người dùng'))),
      h('div', { class: 'acct-plan' + (pro ? ' pro' : '') }, plan,
        pro ? null : h('button', { type: 'button', class: 'btn', on: { click: () => { d.close(); promoModal(); } } }, 'Nâng cấp Pro')),
      h('div', { class: 'acct-actions' }, h('a', { class: 'btn alt', href: '#/account', on: { click: () => d.close() } }, 'Đổi mật khẩu'),
        h('button', { type: 'button', class: 'btn alt', on: { click: () => { d.close(); signOutNow(); } } }, 'Đăng xuất'))));
    d.classList.add('acct-dlg');
  }
  const ago = (s) => (s < 90 ? 'vừa xong' : s < 3600 ? Math.round(s / 60) + ' phút trước' : s < 86400 ? Math.round(s / 3600) + ' giờ trước' : Math.round(s / 86400) + ' ngày trước');
  async function devicesModal() {
    const box = h('div', { class: 'small' }, h('span', { class: 'muted' }, 'Đang tải…'));
    modal('Các thiết bị của tôi', box);
    try {
      const r = await api('GET', '/my-devices');
      box.replaceChildren(r.devices.length ? [h('p', { class: 'muted' }, `Thiết bị nghỉ quá ${r.idle_min} phút được xem là không hoạt động.`), r.devices.map((x) => h('div', { class: 'dev' },
        h('b', {}, x.label), x.current ? h('span', { class: 'okc' }, ' · thiết bị này') : null, h('br'),
        h('span', { class: x.active ? 'okc' : 'muted' }, x.active ? '● Đang hoạt động' : '○ Đang nghỉ'), ` · dùng lần cuối ${x.idle_sec >= 1e9 ? 'không rõ' : ago(x.idle_sec)}`))]
        : h('span', { class: 'muted' }, 'Chưa có thiết bị nào được ghi nhận.'));
    } catch (e) { box.replaceChildren(h('span', { class: 'err' }, 'Không tải được danh sách thiết bị: ' + e.message)); }
  }
  // Thông tin gói Pro (giống web dự toán)
  const payHtml = (L) => `<div class="pay">
    <div class="pay-head"><b>Nâng cấp Pro</b><span>Không giới hạn dự án · xuất/in không giới hạn · ${L.pro_members} thành viên/dự án${L.pro_devices > 0 ? ` · ${L.pro_devices} thiết bị` : ''}</span></div>
    <table class="pay-plans">
      <tr><td><b>Free</b><small>${L.free_projects} dự án, ${L.free_exports} lần xuất/ngày, ${L.free_pages} biên bản/lần, ${L.free_members} thành viên${L.free_devices > 0 ? `, ${L.free_devices} thiết bị` : ''}</small></td><td class="pay-price"><b>0 VNĐ</b></td><td></td></tr>
      <tr><td><b>Pro 3 tháng</b></td><td class="pay-price"><b>499.000 VNĐ</b></td><td><code>3m</code></td></tr>
      <tr class="pay-hot"><td><b>Doanh nghiệp (1 năm)</b><span class="pay-off">-50%</span></td><td class="pay-price"><s>3.980.000 VNĐ</s><b>1.990.000 VNĐ</b></td><td><code>biz</code></td></tr>
    </table>
    <div class="pay-qr"><img src="/qr-techcombank.png" alt="QR chuyển khoản Techcombank"><div><span>Quét mã QR bằng app ngân hàng, hoặc chuyển khoản thủ công:</span><b>Techcombank</b><span class="pay-stk">2786 2786 2786</span><span>HKD BỒI DƯỠNG NGHIỆP VỤ KỸ SƯ XÂY DỰNG ĐÀ NẴNG</span></div></div>
    <div class="pay-msg">Tin nhắn thanh toán như sau: <b>Email + mã gói</b><br>(Ví dụ: <b>hscl.io@gmail.com 3m</b>)</div>
    <div class="pay-zalo">Liên hệ Zalo <a href="https://zalo.me/1683540312005804068" target="_blank" rel="noopener noreferrer"><b>TT bồi dưỡng nghiệp vụ KSXD ĐN</b></a> để được dùng bản PRO</div></div>`;
  async function promoModal() {
    const box = h('div'), pay = h('div', { html: payHtml(lim()) });
    if (ME.guest && /^https?:/.test(API)) fetch(API + '/api/limits').then((r) => r.json()).then((x) => { limits = { ...limits, ...x }; pay.innerHTML = payHtml(limits); }).catch(() => { /* máy chủ đang ngủ: dùng mặc định */ });
    const dlg = modal('Thông tin khuyến mãi', pay, h('p', { class: 'small' }, 'Nội dung chuyển khoản: ', h('b', {}, (ME.email || 'email đăng ký') + ' + mã gói'), '. Sau khi được kích hoạt, tải lại trang.'), box);
    dlg.classList.add('promo-dlg');
    let j = {};
    try { const r = await fetch('/data/khuyen-mai.json', { cache: 'no-store' }); if (r.ok) j = await r.json(); } catch (e) { /* dùng mặc định */ }
    const items = Array.isArray(j.items) ? j.items.map(String).filter(Boolean) : [];
    if (items.length) box.replaceChildren(h('ul', {}, items.map((t) => h('li', {}, t))));
  }
  // Mở Thành viên của dự án đang xem; không đứng trong dự án nào thì cho chọn. Quyền do máy chủ kiểm tra.
  async function openMembers() {
    const go = (id) => membersModal(id);
    const cur = /^#\/p\/([^/]+)/.exec(location.hash);
    if (cur) return go(cur[1]);
    let list;
    try { list = await api('GET', '/projects'); } catch (e) { return fail(e); }
    if (!list.length) return toast('Chưa có dự án trên Cloud. Hãy lưu dự án trước.', true);
    if (list.length === 1) return go(list[0].id);
    const d = modal('Chọn dự án để xem thành viên', list.map((p) => h('div', { class: 'dev' }, h('button', { type: 'button', class: 'btn alt sm', on: { click: () => { d.close(); go(p.id); } } }, p.name))));
  }
  function acctMenu(anchor) {
    if (document.querySelector('.acct-menu')) return closeAcct();
    const guest = !!ME.guest, go = (hash) => () => { location.hash = hash; };
    const items = guest
      ? [['Tài khoản', go('#/account')], ['Dự án trên trình duyệt', projectsDialog], ['Đăng nhập / đăng ký', go('#/login')], ['Thông tin khuyến mãi', promoModal, 'promo']]
      : [['Tài khoản', accountModal], ['Dự án trên Cloud', projectsDialog], ['Thành viên dự án', openMembers], ['Lời mời tham gia', () => invitesModal()], ['Các thiết bị của tôi', devicesModal], ['Thông tin khuyến mãi', promoModal, 'promo']];
    if (!guest && ME.manage_users) items.splice(1, 0, ['Người dùng', go('#/users')]);
    const m = h('div', { class: 'acct-menu', role: 'menu' }, items.map(([t, fn, c]) => h('button', { type: 'button', role: 'menuitem', class: c || '', on: { click: (e) => { e.stopPropagation(); closeAcct(); fn(); } } }, t)));
    m.addEventListener('keydown', (e) => {
      const it = [...m.querySelectorAll('button')], i = it.indexOf(document.activeElement);
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); it[(i + (e.key === 'ArrowDown' ? 1 : -1) + it.length) % it.length].focus(); }
      else if (e.key === 'Escape') { e.preventDefault(); closeAcct(); anchor.focus(); }
    });
    document.body.append(m);
    const r = anchor.getBoundingClientRect();
    m.style.left = Math.max(4, Math.min(r.right - m.offsetWidth, innerWidth - m.offsetWidth - 4)) + 'px';
    m.style.top = r.bottom + 4 + 'px';
    anchor.setAttribute('aria-expanded', 'true');
    document.addEventListener('mousedown', acctOutside, true);
    m.querySelector('button').focus({ preventScroll: true });
  }

  // ---------- đăng nhập (Supabase Auth) ----------
  const PW_NOTE = 'Mật khẩu tối thiểu 8 ký tự, gồm cả chữ và số.';
  const pwErr = (p) => (p.length < 8 || !/[A-Za-z]/.test(p) || !/\d/.test(p) ? PW_NOTE : '');
  function authCard(title, form, foot) {
    root.replaceChildren(h('div', { class: 'login' }, h('div', { class: 'card' }, h('h2', {}, title), form), foot));
  }
  // Đăng nhập/đăng ký là hộp thoại nổi trên giao diện đang xem
  const closeAuth = () => document.querySelectorAll('dialog.auth-dlg').forEach((d) => { d.close(); d.remove(); });
  function authPop(title, form, foot) {
    let d = document.querySelector('dialog.auth-dlg');
    if (!d) {
      d = h('dialog', { class: 'auth-dlg' });
      d.addEventListener('close', () => d.remove());
      document.body.append(d);
    }
    d.replaceChildren(h('div', { class: 'login' }, h('div', { class: 'card' },
      h('button', { type: 'button', class: 'auth-x', 'aria-label': 'Đóng', on: { click: () => d.close() } }, '×'),
      h('h2', {}, title), form), foot));
    if (!d.open) d.showModal();
    const first = d.querySelector('input'); if (first) first.focus();
  }
  const tryLink = (text) => h('a', { href: '#/projects', on: { click: (e) => { e.preventDefault(); closeAuth(); } } }, text);
  const showPw = (...inputs) => h('label', { class: 'show-pw' }, h('input', { type: 'checkbox', on: { change: (e) => inputs.forEach((i) => (i.type = e.target.checked ? 'text' : 'password')) } }), ' Hiện mật khẩu');
  async function working(form, label, fn) {   // chặn bấm 2 lần và cho biết đang xử lý
    const b = form.querySelector('[type=submit]'), text = b.textContent;
    if (b.disabled) return;
    b.disabled = true; b.textContent = label;
    try { await fn(); } finally { b.disabled = false; b.textContent = text; }
  }
  function loginPage(note) {
    const err = h('div', { class: 'err', role: 'alert' });
    const email = h('input', { type: 'email', autocomplete: 'username', required: true });
    const pw = h('input', { type: 'password', autocomplete: 'current-password', required: true });
    const form = h('form', { on: { submit: async (e) => {
      e.preventDefault(); err.textContent = '';
      await working(form, 'Đang đăng nhập…', async () => {
        try { await Auth.signIn(email.value.trim(), pw.value); closeAuth(); ME = null; location.hash = afterLogin(); route(); }
        catch (x) { err.className = 'err'; err.textContent = x.message; }
      });
    } } },
      h('div', { class: 'fld' }, h('label', {}, 'Email'), email),
      h('div', { class: 'fld', style: 'margin-top:10px' }, h('label', {}, 'Mật khẩu'), pw), showPw(pw),
      err, h('button', { class: 'btn', type: 'submit' }, 'Đăng nhập'), ' ',
      h('button', { class: 'btn alt', type: 'button', on: { click: async () => {
        if (!email.value.trim()) { err.textContent = 'Nhập email trước.'; return; }
        try { await Auth.resetPassword(email.value.trim()); err.className = 'muted small'; err.textContent = 'Đã gửi thư đặt lại mật khẩu. Kiểm tra hộp thư.'; }
        catch (x) { err.className = 'err'; err.textContent = x.message; }
      } } }, 'Quên mật khẩu'));
    authPop('Đăng nhập', h('div', {}, typeof note === 'string' ? h('p', { class: 'small' }, note) : null, form), h('p', { class: 'muted small' }, 'Chưa có tài khoản? ', h('a', { href: '#/signup' }, 'Đăng ký'), '. Sau khi đăng ký, nhờ quản trị dự án mời đúng email đó.', h('br'), tryLink('Tiếp tục dùng thử không cần đăng nhập')));
  }
  function signupPage() {
    const err = h('div', { class: 'err', role: 'alert' });
    const name = h('input', { type: 'text', autocomplete: 'name', required: true });
    const email = h('input', { type: 'email', autocomplete: 'username', required: true });
    const pw = h('input', { type: 'password', autocomplete: 'new-password', required: true });
    const form = h('form', { on: { submit: async (e) => {
      e.preventDefault(); err.textContent = '';
      const pe = pwErr(pw.value); if (pe) { err.textContent = pe; return; }
      await working(form, 'Đang đăng ký…', async () => { try {
        const r = await Auth.signUp(name.value.trim(), email.value.trim(), pw.value);
        if (r.needConfirm) authPop('Kiểm tra email', h('p', {}, 'Đã gửi thư xác nhận. Bấm liên kết trong thư rồi đăng nhập.'), h('a', { href: '#/login' }, 'Về đăng nhập'));
        else {   // đăng ký xong: vào ngay sheet Danh mục HS (còn dự án dùng thử thì về danh sách để chuyển lên)
          closeAuth(); ME = null;
          try { localStorage.removeItem('sheet:new'); } catch (e) { /* bỏ qua */ }
          location.hash = !readDraft() && QLLocal.count() ? '#/projects' : '#/new'; route();
        }
      } catch (x) { err.textContent = x.message; } });
    } } },
      h('div', { class: 'fld' }, h('label', {}, 'Họ tên'), name),
      h('div', { class: 'fld', style: 'margin-top:10px' }, h('label', {}, 'Email'), email),
      h('div', { class: 'fld', style: 'margin-top:10px' }, h('label', {}, 'Mật khẩu'), pw), showPw(pw), h('p', { class: 'muted small' }, PW_NOTE),
      err, h('button', { class: 'btn', type: 'submit' }, 'Đăng ký'));
    authPop('Đăng ký tài khoản', form, h('p', { class: 'muted small' }, h('a', { href: '#/login' }, 'Quay lại đăng nhập'), ' · ', tryLink('Dùng thử không cần đăng nhập')));
  }
  // Bấm liên kết "đặt lại mật khẩu" trong email: Supabase đăng nhập tạm và phát sự kiện PASSWORD_RECOVERY.
  function resetPage() {
    const err = h('div', { class: 'err', role: 'alert' });
    const a = h('input', { type: 'password', autocomplete: 'new-password' }), b = h('input', { type: 'password', autocomplete: 'new-password' });
    const form = h('form', { on: { submit: async (e) => {
      e.preventDefault(); err.textContent = '';
      const pe = pwErr(a.value); if (pe) { err.textContent = pe; return; }
      if (a.value !== b.value) { err.textContent = 'Hai mật khẩu không khớp.'; return; }
      try { await Auth.setPassword(a.value); toast('Đã đổi mật khẩu.'); location.hash = '#/projects'; } catch (x) { err.textContent = x.message; }
    } } },
      h('div', { class: 'fld' }, h('label', {}, 'Mật khẩu mới'), a), h('div', { class: 'fld', style: 'margin:10px 0' }, h('label', {}, 'Nhập lại mật khẩu mới'), b),
      h('p', { class: 'muted small' }, PW_NOTE), err, h('button', { class: 'btn', type: 'submit' }, 'Lưu mật khẩu'));
    authCard('Đặt mật khẩu mới', form, h('span'));
  }

  // ---------- chuyển dữ liệu dùng thử lên tài khoản ----------
  async function importLocal() {
    const order = CAT.templates.map((t) => t.code);
    let np = 0, nd = 0, bad = 0, badTpl = 0;
    if (!ME.pro && ME.role !== 'admin') {
      const have = (await api('GET', '/projects')).filter((p) => p.owned).length;
      if (have + QLLocal.count() > lim().free_projects) throw new Error(`Bản miễn phí chỉ được ${lim().free_projects} dự án, không đủ chỗ để chuyển. Mua bản quyền rồi chuyển.`);
    }
    for (const x of QLLocal.dump()) {
      const p = await api('POST', '/projects', { name: x.project.name, data: x.project.data }); np++;
      const docs = x.documents.slice().sort((a, b) => order.indexOf(a.template_code) - order.indexOf(b.template_code));
      for (const d of docs) {
        try {
          await api('POST', `/projects/${p.id}/documents`, { template_code: d.template_code, number: d.number, data: d.data });
          nd++;
        } catch (e) { bad++; }
      }
      for (const [code, m] of Object.entries(x.templates || {})) {   // mẫu Word riêng của dự án
        try { await api('PUT', `/projects/${p.id}/templates/${code}`, { name: m.name, content: m.content }); } catch (e) { badTpl++; }
      }
    }
    QLLocal.clear();
    toast(`Đã chuyển ${np} dự án, ${nd} biên bản lên tài khoản.` + (bad ? ` ${bad} biên bản chưa chuyển được; bản gốc vẫn còn trong trình duyệt (khóa qlcl_local_v1_backup).` : '') + (badTpl ? ` ${badTpl} mẫu Word chưa chuyển được, hãy tải lên lại.` : ''), !!(bad || badTpl));
  }

  // ---------- danh sách dự án ----------
  function renameProject(p, done = projectsPage) {
    const input = h('input', { type: 'text', value: p.name, 'aria-label': 'Tên dự án' });
    const save = async () => {
      const name = input.value.trim(); if (!name) return toast('Nhập tên dự án.', true);
      try {
        const full = await api('GET', '/projects/' + p.id);   // PUT ghi đè data nên phải lấy bản đầy đủ trước
        await api('PUT', '/projects/' + p.id, { name, data: full.data, version: (full.data && full.data._iv) || 0 });
        d.close(); toast('Đã đổi tên dự án.'); done();
      } catch (e) { fail(e); }
    };
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') save(); });
    const d = modal('Đổi tên dự án', input, h('div', { class: 'bar', style: 'margin-top:10px' }, h('button', { type: 'button', class: 'btn', on: { click: save } }, 'Lưu tên')));
    input.select();
  }
  // ---------- hộp thoại Dự án: nằm trên cùng, khóa giao diện phía sau, kéo thả được, cao/rộng theo số dự án ----------
  let projDlg = null;
  const closeProjects = () => { if (projDlg) { projDlg.remove(); projDlg = null; } };
  async function projectsDialog() {
    let list;
    try { list = await api('GET', '/projects'); } catch (e) { return fail(e); }
    const at = projDlg && { left: projDlg.style.left, top: projDlg.style.top };   // vẽ lại thì giữ nguyên vị trí
    closeProjects();
    const go = (hash) => { closeProjects(); location.hash = hash; };
    const name = h('input', { type: 'text', placeholder: 'Tên dự án mới' });
    const create = async () => {
      if (!name.value.trim()) return toast('Nhập tên dự án.', true);
      try { const p = await api('POST', '/projects', { name: name.value, data: sampleProject() }); go(`#/p/${p.id}/sheet`); } catch (e) { fail(e); }
    };
    name.addEventListener('keydown', (e) => { if (e.key === 'Enter') create(); });
    const head = h('div', { class: 'proj-head' }, h('b', {}, 'Dự án'), h('button', { type: 'button', class: 'proj-x', title: 'Đóng', 'aria-label': 'Đóng', on: { click: closeProjects } }, '×'));
    const d = h('dialog', { class: 'proj-dlg', 'aria-label': 'Dự án' }, head,
      h('div', { class: 'proj-body' }, h('div', { class: 'bar' }, h('div', { class: 'grow' }, name), h('button', { type: 'button', class: 'btn', on: { click: create } }, 'Tạo dự án')),
        list.length ? h('div', { class: 'proj-list' }, h('table', { class: 'list' }, h('tr', {}, ['Dự án', 'Vai trò của bạn', 'Cập nhật', 'Ghi chú'].map((t) => h('th', {}, t))),
          list.map((p) => h('tr', { class: 'row', on: { click: () => go(`#/p/${p.id}/sheet`) } }, h('td', {}, p.name), h('td', {}, partyName(p.party)), h('td', {}, fmtTime(p.updated_at)),
            h('td', {}, p.can_edit ? h('button', { type: 'button', class: 'btn alt sm', on: { click: (e) => { e.stopPropagation(); renameProject(p, projectsDialog); } } }, 'Đổi tên dự án') : null)))))
          : h('p', { class: 'muted' }, 'Chưa có dự án nào.')));
    head.addEventListener('pointerdown', (e) => {
      if (e.button || e.target.closest('button')) return;
      const r = d.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top;
      head.setPointerCapture(e.pointerId);
      head.onpointermove = (m) => {   // không cho kéo ra khỏi màn hình
        d.style.left = Math.max(0, Math.min(m.clientX - dx, innerWidth - d.offsetWidth)) + 'px';
        d.style.top = Math.max(0, Math.min(m.clientY - dy, innerHeight - head.offsetHeight)) + 'px';
      };
      head.onpointerup = head.onpointercancel = () => { head.onpointermove = null; };
    });
    d.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeProjects(); });
    d.addEventListener('cancel', (e) => { e.preventDefault(); closeProjects(); });
    document.body.append(d); d.showModal(); projDlg = d;
    Object.assign(d.style, at || { left: Math.max(0, (innerWidth - d.offsetWidth) / 2) + 'px', top: '80px' });
  }
  window.QLOpenProjects = projectsDialog;
  window.addEventListener('hashchange', closeProjects);

  async function projectsPage() {
    const list = await api('GET', '/projects');
    const name = h('input', { type: 'text', placeholder: 'Tên dự án mới' });
    const n = !ME.guest ? QLLocal.count() : 0;
    if (!list.length && !n) {   // chưa có dự án nào: mở luôn bảng nhập liệu, bấm Lưu mới đặt tên
      history.replaceState(null, '', '#/new'); shown = '#/new';
      return draftPage();
    }
    shell(h('div', {},
      h('h2', {}, 'Dự án'),
      n ? h('div', { class: 'card' }, h('p', {}, `Trình duyệt này còn ${n} dự án làm lúc dùng thử. Chuyển lên tài khoản để lưu đám mây?`), h('div', { class: 'bar' },
        h('button', { class: 'btn', on: { click: async (e) => { e.target.disabled = true; try { await importLocal(); projectsPage(); } catch (x) { fail(x); e.target.disabled = false; } } } }, 'Chuyển lên tài khoản'),
        h('button', { class: 'btn alt', on: { click: () => { if (confirm('Bỏ dữ liệu dùng thử? (Vẫn còn một bản lưu dự phòng trong trình duyệt.)')) { QLLocal.clear(); projectsPage(); } } } }, 'Bỏ dữ liệu dùng thử'))) : null,
      h('div', { class: 'card' }, h('div', { class: 'bar' }, h('div', { class: 'grow' }, name),
        h('button', { class: 'btn', on: { click: async () => {
          if (!name.value.trim()) return toast('Nhập tên dự án.', true);
          try { const p = await api('POST', '/projects', { name: name.value, data: sampleProject() }); location.hash = `#/p/${p.id}/sheet`; } catch (e) { fail(e); }
        } } }, 'Tạo dự án'))),
      list.length ? h('table', { class: 'list' }, h('tr', {}, h('th', {}, 'Dự án'), h('th', {}, 'Vai trò của bạn'), h('th', {}, 'Cập nhật'), h('th', {}, 'Ghi chú')),
        list.map((p) => h('tr', { class: 'row', on: { pointerenter: () => prefetch('/projects/' + p.id), pointerdown: () => prefetch('/projects/' + p.id), click: () => (location.hash = `#/p/${p.id}/sheet`) } }, h('td', {}, p.name), h('td', {}, partyName(p.party)), h('td', {}, fmtTime(p.updated_at)),
          h('td', {}, p.can_edit ? h('button', { type: 'button', class: 'btn alt sm', on: { click: (e) => { e.stopPropagation(); renameProject(p); } } }, 'Đổi tên dự án') : null))))
        : h('p', { class: 'muted' }, 'Chưa có dự án nào. Tạo dự án ở trên.')), 'projects');
  }

  // ---------- bản nháp: mở web là nhập được ngay, chỉ tạo dự án khi bấm Lưu ----------
  const DRAFT = 'qlcl_draft';
  const readDraft = () => { try { return JSON.parse(localStorage.getItem(DRAFT) || 'null'); } catch (e) { return null; } };
  const saveDraft = (proj) => { try { localStorage.setItem(DRAFT, JSON.stringify({ data: proj.data })); saveLast('#/new'); } catch (e) { toast('Trình duyệt không giữ được bản nháp. Hãy bấm Lưu.', true); } };
  const clearDraft = () => { try { localStorage.removeItem(DRAFT); } catch (e) { /* bị chặn */ } };
  // ---------- nhớ dự án/biên bản đang làm (riêng từng tài khoản) để mở lại khi vào web ----------
  const lastKey = () => 'qlcl_last_' + (isGuest() ? 'guest' : uidNow());
  const readLast = () => { try { const v = localStorage.getItem(lastKey()) || ''; return /^#\/(new|p\/[^/]+(\/\w+)?|d\/[^/]+)$/.test(v) ? v : ''; } catch (e) { return ''; } };
  const saveLast = (hash) => { try { localStorage.setItem(lastKey(), hash); } catch (e) { /* bị chặn */ } };
  let restored = '';   // địa chỉ vừa tự mở lại; nếu dự án đã bị xóa/mất quyền thì về danh sách
  const afterLogin = () => (readDraft() ? '#/new' : (!QLLocal.count() && readLast()) || '#/projects');
  async function draftPage() {
    const d = readDraft();
    // Lần đầu: không có bản nháp và chưa có dự án nào (trên trình duyệt lẫn tài khoản)
    const first = !(d && d.data) && !QLLocal.count() && (ME.guest || !(await api('GET', '/projects').catch(() => [1])).length);
    const proj = { id: 'new', name: '', data: (d && d.data) || (first ? sampleProject() : blankProject()), party: 'quan_tri', can_edit: true, draft: true };
    ownsCur = true;
    cleanup = await window.QLSheets.page({ h, api, toast, fail, CAT, root, slug, ME, sampleProject, acctMenu, prefetch: () => {}, saveDraft, clearDraft, canWrite: true, exportDocs, themeBtn, userBox, needLogin }, proj);
  }

  // ---------- trang dự án ----------
  async function projectPage(id, tab, pre) {
    const url = '/projects/' + id;
    const snap = tab === 'sheet' && !pre && !ME.guest && !cache.has(url) && readSnap(id);
    if (snap) {   // hiện bản đã lưu trên máy (chỉ đọc để không ghi đè), có dữ liệu mới thì vẽ lại
      const at = location.hash;
      setTitle(snap.name); ownsCur = false;
      cleanup = await window.QLSheets.page({ h, api, toast, fail, CAT, root, slug, ME, sampleProject, acctMenu, prefetch, canWrite: false, exportDocs, themeBtn, userBox, needLogin }, snap);
      toast('Đang đồng bộ dữ liệu mới, tạm thời chỉ xem…');
      load(url).then(() => { if (location.hash === at) route(); }).catch((e) => {
        if (!kicked(e) && (e.status === 403 || e.status === 404)) { dropSnap(); if (location.hash === at) route(); } else fail(e);
      });
      return;
    }
    // Gọi song song thông tin dự án và dữ liệu của tab để giảm thời gian chờ
    const extra = !['sheet', 'print', 'settings', 'comments'].includes(tab) ? api('GET', `/projects/${id}/documents`) : null;
    const [proj, data] = await Promise.all([pre || api('GET', '/projects/' + id), extra]);
    setTitle(proj.name); ownsCur = !!proj.can_edit;
    if (tab === 'sheet') { cleanup = await window.QLSheets.page({ h, api, toast, fail, CAT, root, slug, ME, sampleProject, acctMenu, prefetch, canWrite: canWrite(), exportDocs, themeBtn, userBox, needLogin, onDeleted: () => { saveLast(''); toast('Đã xóa dự án.'); location.hash = '#/projects'; } }, proj); return; }
    const tabs = [['sheet', 'Bảng tính'], ['docs', 'Biên bản'], ['print', 'In hàng loạt'], ['settings', 'Thông tin dự án'], ['comments', 'Bình luận']];
    const body = h('div');
    shell(h('div', {}, h('h2', {}, proj.name), h('p', { class: 'muted small' }, 'Vai trò của bạn: ' + partyName(proj.party)),
      h('div', { class: 'tabs' }, tabs.slice(0, 1).map(([k, l]) => h('a', { href: `#/p/${id}/${k}`, class: k === tab ? 'on' : '', on: { pointerenter: () => { prefetch('/projects/' + id); if (k === 'docs' || k === 'members') prefetch(`/projects/${id}/${k}`); }, click: (e) => { if (ME.guest && k === 'comments') { e.preventDefault(); needLogin(); } } } }, l))), body), 'projects');
    if (tab === 'print') await printTab(body, proj);
    else if (tab === 'settings') settingsTab(body, proj);
    else if (tab === 'comments' && !ME.guest) body.append(await commentsBox(proj.id));
    else await docsTab(body, proj, data || await api('GET', `/projects/${id}/documents`));
  }

  async function docsTab(body, proj, docs) {
    const canEdit = canWrite();
    const sel = h('select', {}, CAT.groups.map((g) => h('optgroup', { label: g }, CAT.templates.filter((t) => t.group === g && t.kind !== 'chi_muc_danh_muc').map((t) => h('option', { value: t.code }, `${t.code} · ${t.name}`)))));
    const q = h('input', { type: 'text', placeholder: 'Tìm theo số, đối tượng…' });
    const out = h('div');
    const draw = () => {
      const term = q.value.trim().toLowerCase();
      const rows = docs.filter((d) => (!term || (d.number + ' ' + d.label + ' ' + d.template_code).toLowerCase().includes(term)));
      out.replaceChildren(rows.length ? CAT.groups.map((g) => {
        const gr = rows.filter((d) => tplByCode(d.template_code).group === g); if (!gr.length) return null;
        return h('div', {}, h('div', { class: 'group-head' }, g), h('table', { class: 'list' },
          h('tr', {}, h('th', {}, 'Biểu mẫu'), h('th', {}, 'Số'), h('th', {}, 'Nội dung'), h('th', {}, 'Cập nhật')),
          gr.map((d) => h('tr', { class: 'row', on: { pointerenter: () => prefetch('/documents/' + d.id + '?include=project'), pointerdown: () => prefetch('/documents/' + d.id + '?include=project'), click: () => (location.hash = '#/d/' + d.id) } },
            h('td', {}, d.template_code + ' · ' + tplByCode(d.template_code).name), h('td', {}, d.number), h('td', {}, d.label),
            h('td', {}, fmtTime(d.updated_at), h('div', { class: 'muted small' }, d.updated_by_name || ''))))));
      }) : h('p', { class: 'muted' }, docs.length ? 'Không có biên bản khớp bộ lọc.' : 'Chưa có biên bản. Chọn biểu mẫu rồi bấm Tạo biên bản.'));
    };
    q.addEventListener('input', draw); draw();
    body.append(
      canEdit ? h('div', { class: 'card' }, h('div', { class: 'bar' }, h('div', { class: 'grow' }, sel),
        h('button', { class: 'btn', on: { click: async () => {
          const tpl = tplByCode(sel.value);
          try { const d = await api('POST', `/projects/${proj.id}/documents`, { template_code: tpl.code, number: '', data: R.defaultData(tpl, proj) }); location.hash = '#/d/' + d.id; } catch (e) { fail(e); }
        } } }, 'Tạo biên bản'))) : null,
      h('div', { class: 'bar' }, h('div', { class: 'grow' }, q)), out);
  }

  async function printTab(body, proj) {
    const checks = {};
    const from = h('input', { type: 'date' }), to = h('input', { type: 'date' });
    const info = h('p', { class: 'muted' }), prev = h('div', { class: 'preview', hidden: true });
    let printBtn, wordBtn;
    const tplBox = h('div', {}, CAT.groups.map((g) => {
      const items = CAT.templates.filter((t) => t.group === g && t.kind !== 'chi_muc_danh_muc');
      const boxes = items.map((t) => { const c = h('input', { type: 'checkbox', checked: true }); checks[t.code] = c; return h('label', {}, c, ` ${t.code} · ${t.name}`); });
      const all = h('input', { type: 'checkbox', checked: true, on: { change: (e) => items.forEach((t) => (checks[t.code].checked = e.target.checked)) } });
      return h('div', { class: 'card' }, h('label', { class: 'group-head' }, all, ' ' + g), h('div', { class: 'stdbox' }, boxes));
    }));
    let pages = '', gathered = [], query = '', locked = false;
    const render = (docs) => docs.map((d) => R.renderDoc(tplByCode(d.template_code), d, proj, CAT)).join('\n');
    const toItems = (docs) => docs.map((d) => ({ tpl: tplByCode(d.template_code), doc: d }));
    const run = async () => {
      const codes = Object.keys(checks).filter((c) => checks[c].checked);
      if (!codes.length) return toast('Chọn ít nhất một biểu mẫu.', true);
      try {
        const q = new URLSearchParams({ templates: codes.join(',') });
        if (from.value) q.set('from', from.value); if (to.value) q.set('to', to.value);
        query = `/projects/${proj.id}/print?` + q;
        const docs = await api('GET', query);
        locked = docs.length > 0 && !docs[0].data;   // Free: chỉ có danh sách, nội dung lấy khi bấm in/xuất
        pages = locked ? '' : render(docs); gathered = locked ? [] : toItems(docs);
        printRoot.innerHTML = ''; prev.hidden = !docs.length;
        if (locked) prev.replaceChildren(h('ul', {}, docs.map((d) => h('li', {}, `${d.template_code} · ${d.number || '(chưa có số)'} ${d.label}`))));
        else prev.innerHTML = pages;
        info.textContent = docs.length ? `${docs.length} biên bản sẵn sàng, xếp theo nhóm và số biên bản.` + (locked ? ` Bản miễn phí: mỗi lần in hoặc xuất tính 1 lượt, tối đa ${lim().free_pages} biên bản.` : '') : 'Không có biên bản nào khớp lựa chọn.';
        printBtn.disabled = !docs.length; wordBtn.disabled = !ME.guest && !docs.length;
      } catch (e) { fail(e); }
    };
    const doPrint = async () => {
      if (!locked) return printLimited(pages);
      try {
        const r = await api('POST', query);
        if (r.max_pages) toast(`Bản miễn phí: in ${r.docs.length}/${r.total} biên bản, còn ${r.left} lượt hôm nay.`);
        printRoot.innerHTML = QLWord.limit(render(r.docs), r.max_pages).html; window.print();
      } catch (e) { fail(e); }
    };
    const doWord = async () => {
      if (ME.guest) return needLogin();
      const base = `${slug(proj.name)}-${new Date().toISOString().slice(0, 10)}`;
      if (!locked) return exportDocs(proj, gathered, base);
      try { const r = await api('POST', query); await exportDocs(proj, toItems(r.docs), base, undefined, r); } catch (e) { fail(e); }
    };
    printBtn = h('button', { class: 'btn alt', disabled: true, on: { click: doPrint } }, 'In tất cả / Lưu PDF');
    wordBtn = h('button', { class: 'btn ok', disabled: !ME.guest, on: { click: doWord } }, 'Tải file Word');
    body.append(h('div', { class: 'card' },
      h('div', { class: 'grid2' }, h('div', { class: 'fld' }, h('label', {}, 'Cập nhật từ ngày'), from), h('div', { class: 'fld' }, h('label', {}, 'Đến ngày'), to))),
      h('h3', {}, 'Biểu mẫu cần in'), tplBox,
      h('div', { class: 'bar' }, h('button', { class: 'btn', on: { click: run } }, 'Gom biên bản'), wordBtn, printBtn,
        h('span', { class: 'muted small' }, 'File Word gồm mọi biên bản đã gom, mỗi biên bản một trang; mở bằng Word để chỉnh sửa rồi in.')),
      info, prev);
  }

  async function pendingInvites(proj, refresh) {
    const list = await api('GET', `/projects/${proj.id}/invites`);
    if (!list.length) return null;
    const copy = async () => { try { await navigator.clipboard.writeText(`Bạn được mời vào dự án "${proj.name}". Mở ${location.origin} và đăng nhập bằng đúng email được mời để chấp nhận.`); toast('Đã sao chép lời nhắn.'); } catch (e) { toast(location.origin); } };
    return h('div', { class: 'card' }, h('h3', {}, 'Lời mời đang chờ'), h('table', { class: 'list' }, list.map((i) => h('tr', {}, h('td', {}, i.email), h('td', {}, partyName(i.party)),
      h('td', {}, h('button', { class: 'btn alt sm', on: { click: copy } }, 'Sao chép lời nhắn'), ' ',
        h('button', { class: 'btn alt sm', on: { click: async () => { try { await api('DELETE', `/invites/${i.id}`); refresh(); } catch (e) { fail(e); } } } }, 'Thu hồi'))))));
  }
  async function invitesModal(list) {
    try { list = list || await api('GET', '/invites'); } catch (e) { return fail(e); }
    const d = modal('Lời mời tham gia dự án', list.length ? list.map((i) => h('div', { class: 'dev' }, h('b', {}, i.project_name), ` · ${partyName(i.party)} · mời bởi ${i.invited_by_name || '?'} `,
      h('button', { class: 'btn sm', on: { click: async () => { try { const r = await api('POST', `/invites/${i.id}/accept`); d.close(); location.hash = `#/p/${r.project_id}/sheet`; } catch (e) { fail(e); } } } }, 'Chấp nhận'), ' ',
      h('button', { class: 'btn alt sm', on: { click: async (e) => { const row = e.target.parentElement; try { await api('DELETE', `/invites/${i.id}`); row.remove(); } catch (x) { fail(x); } } } }, 'Từ chối')))
      : h('p', { class: 'muted' }, 'Không có lời mời nào.'));
  }
  let invitesChecked = '';   // báo lời mời một lần sau khi đăng nhập
  function checkInvites() {
    if (ME.guest || invitesChecked === uidNow()) return;
    invitesChecked = uidNow();
    api('GET', '/invites').then((l) => { if (l.length && !document.querySelector('dialog[open]')) invitesModal(l); }).catch(() => {});
  }
  async function membersModal(id) {
    const body = h('div', {}, h('p', { class: 'muted' }, 'Đang tải…'));
    const d = modal('Thành viên dự án', body);
    d.classList.add('mem-dlg');
    const close = () => d.close();
    window.addEventListener('hashchange', close);
    d.addEventListener('close', () => window.removeEventListener('hashchange', close));
    const refresh = async () => {
      try {
        const [proj, rows] = await Promise.all([api('GET', '/projects/' + id), api('GET', `/projects/${id}/members`)]);
        const box = h('div');
        await membersTab(box, proj, rows, refresh);
        body.replaceChildren(h('p', { class: 'muted small' }, `${proj.name} · Vai trò của bạn: ${partyName(proj.party)}`), box);
      } catch (e) { body.replaceChildren(h('p', { class: 'err' }, e.message)); }
    };
    await refresh();
  }
  async function membersTab(body, proj, rows, refresh) {
    const owner = !!proj.can_edit && !ME.guest;   // theo dự án của hộp thoại, không theo trang đang mở phía sau
    const pending = owner ? await pendingInvites(proj, refresh).catch((e) => (fail(e), null)) : null;
    const email = h('input', { type: 'email', placeholder: 'Email tài khoản' });
    const party = h('select', {}, PARTIES.map((p) => h('option', { value: p, selected: p === 'nttc' }, partyName(p))));
    body.append(
      ME.guest ? h('div', { class: 'card' }, h('p', {}, 'Chế độ dùng thử chỉ có một người dùng (bạn, quyền quản trị dự án). Đăng nhập để thêm thành viên và phân vai trò từng bên: chủ đầu tư, TVGS, nhà thầu...'), h('a', { class: 'btn', href: '#/login' }, 'Đăng nhập / đăng ký')) : null,
      owner || ME.guest ? h('div', { class: 'card' }, h('div', { class: 'bar' }, h('div', { class: 'grow' }, email), party,
        h('button', { class: 'btn', on: { click: async () => { if (ME.guest) return needLogin(); try { const r = await api('POST', `/projects/${proj.id}/members`, { email: email.value, party: party.value }); await refresh(); toast(r.message); } catch (e) { fail(e); } } } }, 'Mời thành viên'))) : null,
      h('table', { class: 'list' }, h('tr', {}, h('th', {}, 'Họ tên'), h('th', {}, 'Email'), h('th', {}, 'Vai trò'), owner ? h('th', {}) : null),
        rows.map((m) => h('tr', {}, h('td', {}, m.name), h('td', {}, m.email),
          h('td', {}, owner && !m.is_owner ? h('select', { on: { change: async (e) => { try { await api('PUT', `/projects/${proj.id}/members/${m.id}`, { party: e.target.value }); toast('Đã đổi vai trò.'); } catch (x) { fail(x); } } } },
            PARTIES.map((p) => h('option', { value: p, selected: p === m.party }, partyName(p)))) : partyName(m.party)),
          owner ? h('td', {}, m.is_owner ? 'Người tạo' : h('button', { class: 'btn alt sm', on: { click: async () => { if (!confirm('Gỡ ' + m.name + ' khỏi dự án?')) return; try { await api('DELETE', `/projects/${proj.id}/members/${m.id}`); refresh(); } catch (e) { fail(e); } } } }, 'Gỡ')) : null))),
      pending,
      h('p', { class: 'muted small' }, 'Chỉ quản trị dự án được sửa hồ sơ và quản lý thành viên. Chủ đầu tư, TVQLDA, TVGS được xem và bình luận; các vai trò khác chỉ xem.'));
  }

  function settingsTab(body, proj) {
    const d = { ...blankProject(), ...proj.data, nhan_su: [...(proj.data.nhan_su || [])] };
    const owner = canWrite();
    const name = h('input', { type: 'text', value: proj.name, disabled: !owner });
    const F = [['du_an', 'Tên dự án (in trên biên bản)'], ['dia_diem', 'Địa điểm xây dựng'], ['goi_thau', 'Gói thầu'], ['hang_muc', 'Hạng mục chính'], ['tinh_thanh', 'Tỉnh/thành (ghi ở ngày lập)'],
      ['chu_dau_tu', 'Chủ đầu tư'], ['tvqlda', 'Tư vấn quản lý dự án'], ['tvgs', 'Tư vấn giám sát'], ['tvtk', 'Tư vấn thiết kế'], ['nttc', 'Nhà thầu thi công'], ['nttc_lien_danh', 'Thành viên liên danh (nếu có)'],
      ['hop_dong_so', 'Số hợp đồng thi công'], ['hop_dong_ngay', 'Ngày ký hợp đồng', 'date'], ['don_vi_thi_nghiem', 'Đơn vị thí nghiệm'],
      ['coc_tong_so', 'Tổng số cọc khoan nhồi'], ['coc_thi_nghiem', 'Số cọc thí nghiệm'], ['coc_duong_kinh', 'Đường kính cọc (mm)'], ['coc_chieu_dai', 'Chiều dài cọc thiết kế (m)']];
    const provinces = ['', ...new Set([...(d.tinh_thanh ? [d.tinh_thanh] : []), ...window.QLSheets.PROVINCES])];
    const inputs = F.map(([k, l, t]) => { const i = k === 'tinh_thanh'
      ? h('select', { disabled: !owner, on: { change: () => (d[k] = i.value) } }, provinces.map((p) => h('option', { value: p, selected: p === (d[k] || '') }, p || '— Chọn —')))
      : h('input', { type: t || 'text', value: d[k] || '', disabled: !owner, on: { input: () => (d[k] = i.value) } }); return h('div', { class: 'fld' }, h('label', {}, l), i); });
    const ns = h('div');
    const drawNS = () => ns.replaceChildren(d.nhan_su.map((x, i) => h('div', { class: 'person' },
      h('select', { disabled: !owner, on: { change: (e) => (x.party = e.target.value) } }, ['cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn'].map((p) => h('option', { value: p, selected: p === x.party }, partyName(p)))),
      h('input', { type: 'text', placeholder: 'Họ tên', value: x.ho_ten, disabled: !owner, on: { input: (e) => (x.ho_ten = e.target.value) } }),
      h('input', { type: 'text', placeholder: 'Chức vụ', value: x.chuc_vu, disabled: !owner, on: { input: (e) => (x.chuc_vu = e.target.value) } }),
      owner ? h('button', { class: 'btn alt sm', on: { click: () => { d.nhan_su.splice(i, 1); drawNS(); } } }, '✕') : null)));
    drawNS();
    body.append(h('div', { class: 'card' }, h('div', { class: 'fld' }, h('label', {}, 'Tên dự án (hiển thị trong danh sách)'), name), h('div', { class: 'grid2', style: 'margin-top:12px' }, inputs)),
      h('div', { class: 'card' }, h('h3', {}, 'Nhân sự ký biên bản'), h('p', { class: 'muted small' }, 'Biên bản mới tự điền sẵn người của từng bên.'), ns,
        owner ? h('button', { class: 'btn alt sm', on: { click: () => { d.nhan_su.push({ party: 'tvgs', ho_ten: '', chuc_vu: '' }); drawNS(); } } }, 'Thêm người') : null),
      owner ? h('div', { class: 'bar' },
        h('button', { class: 'btn', on: { click: async () => { try { const r = await api('PUT', `/projects/${proj.id}`, { name: name.value, data: d, version: proj.data._iv || 0 }); if (r && r.data) d._iv = proj.data._iv = r.data._iv; setTitle(name.value.trim()); toast('Đã lưu thông tin dự án.'); } catch (e) { fail(e); } } } }, 'Lưu thông tin dự án'),
        h('button', { class: 'btn alt', on: { click: () => download(`/projects/${proj.id}/export`).catch(fail) } }, 'Tải bản sao lưu (JSON)'),
        h('button', { class: 'btn bad', on: { click: async () => { if (!confirm('Xóa dự án này? Biên bản bên trong không còn truy cập được.')) return; try { await api('DELETE', '/projects/' + proj.id); location.hash = '#/projects'; } catch (e) { fail(e); } } } }, 'Xóa dự án'))
        : h('button', { class: 'btn alt', on: { click: () => download(`/projects/${proj.id}/export`).catch(fail) } }, 'Tải bản sao lưu (JSON)'));
  }

  // ---------- bình luận ----------
  async function commentsBox(pid, docId) {
    const list = h('div'), foot = h('div');
    const input = h('textarea', { placeholder: 'Nhập bình luận…', maxlength: 2000 });
    const load = async () => {
      const r = await api('GET', `/projects/${pid}/comments` + (docId ? '?document_id=' + docId : ''));
      list.replaceChildren(r.items.length ? r.items.map((c) => h('div', { class: 'dev' },
        h('b', {}, `${c.name || 'Người dùng'} · ${partyName(c.party)}`), h('span', { class: 'muted small' }, ' · ' + fmtTime(c.created_at)),
        !docId && c.document_id ? [' · ', h('a', { href: '#/d/' + c.document_id }, `${c.template_code} ${c.number || ''}`)] : null,
        h('div', { style: 'white-space:pre-wrap' }, c.body))) : h('p', { class: 'muted small' }, 'Chưa có bình luận.'));
      return r.can_comment;
    };
    const send = h('button', { type: 'button', class: 'btn', on: { click: async () => {
      if (!input.value.trim()) return toast('Nhập nội dung bình luận.', true);
      send.disabled = true;
      try { await api('POST', `/projects/${pid}/comments`, { document_id: docId || '', body: input.value }); input.value = ''; await load(); } catch (e) { fail(e); }
      send.disabled = false;
    } } }, 'Gửi bình luận');
    // không await: hiện trang ngay, bình luận tải sau
    load().then((can) => { if (can) foot.append(h('div', { class: 'fld' }, input), h('div', { class: 'bar', style: 'margin-top:8px' }, send)); })
      .catch((e) => list.replaceChildren(h('p', { class: 'err' }, e.message)));
    return h('div', { class: 'card' }, h('h3', {}, 'Bình luận'), list, foot);
  }

  // ---------- trình soạn biên bản ----------
  async function docPage(id, pre) {
    const doc = await (pre || api('GET', '/documents/' + id + '?include=project'));
    const proj = doc.project || await api('GET', '/projects/' + doc.project_id);   // chế độ dùng thử không trả kèm dự án
    delete doc.project;
    const tpl = tplByCode(doc.template_code);
    setTitle(proj.name);
    const key = 'draft:' + id;
    const base = R.defaultData(tpl, proj);
    doc.data = { ...base, ...doc.data, f: { ...base.f, ...(doc.data.f || {}) }, t: { ...base.t, ...(doc.data.t || {}) }, parties: { ...base.parties, ...(doc.data.parties || {}) } };
    if (tpl.check_table && !(doc.data.check || []).length) doc.data.check = base.check;
    if (tpl.kind === 'checklist' && !(doc.data.hs || []).length) doc.data.hs = base.hs;
    const editable = canWrite();
    let dirty = false, saving = false, timer = null, retry = null, blocked = false;

    const badge = h('span', { class: 'save saved', role: 'status' }, 'Đã lưu lên đám mây');
    const banner = h('div');
    const setBadge = (cls, txt) => { badge.className = 'save ' + cls; badge.textContent = txt; };
    const backup = () => { try { localStorage.setItem(key, JSON.stringify({ version: doc.version, number: doc.number, data: doc.data })); } catch {} };
    const drop = () => { try { localStorage.removeItem(key); } catch {} };
    function changed() {
      if (!editable || blocked) return;
      dirty = true; setBadge('saving', 'Chờ lưu…'); backup(); clearTimeout(timer); timer = setTimeout(save, 1200); hints();
    }
    async function save() {
      clearTimeout(timer); clearTimeout(retry);
      if (!dirty || blocked) return;
      if (saving) { timer = setTimeout(save, 400); return; }
      saving = true; dirty = false; setBadge('saving', 'Đang lưu…');
      let failed = false;
      try {
        const r = await api('PUT', '/documents/' + id, { version: doc.version, number: doc.number, data: doc.data });
        doc.version = r.version;
        if (!dirty) { drop(); setBadge('saved', 'Đã lưu lên đám mây ' + new Date().toLocaleTimeString('vi-VN')); }
      } catch (e) {
        dirty = true; failed = true;
        if (e.status === 409) {
          blocked = true; setBadge('fail', 'Xung đột phiên bản');
          banner.replaceChildren(h('div', { class: 'card' }, h('b', {}, e.message), h('div', { class: 'bar', style: 'margin-top:8px' },
            h('button', { class: 'btn', on: { click: () => { drop(); docPage(id); } } }, 'Tải bản mới nhất (bỏ thay đổi của tôi)'),
            h('button', { class: 'btn alt', on: { click: () => { doc.version = e.body.current.version; blocked = false; banner.replaceChildren(); save(); } } }, 'Giữ bản của tôi và ghi đè'))));
        } else if (kicked(e)) { setBadge('fail', 'Máy này đang tạm ngắt, chưa lưu'); }
        else if (e.status === 403 || e.status === 404) { blocked = true; setBadge('fail', 'Không lưu được'); fail(e); }
        else { setBadge('fail', 'Mất kết nối, tự thử lại sau 5 giây'); retry = setTimeout(save, 5000); }
      }
      saving = false;
      if (dirty && !failed) timer = setTimeout(save, 300);
    }
    const onUnload = (e) => { if (dirty || saving) { e.preventDefault(); e.returnValue = ''; } };
    window.addEventListener('beforeunload', onUnload);
    window.addEventListener('ql-resume', save);
    cleanup = () => { window.removeEventListener('beforeunload', onUnload); window.removeEventListener('ql-resume', save); if (dirty) return save(); };

    try {
      const raw = JSON.parse(localStorage.getItem(key) || 'null');
      if (editable && raw && raw.version === doc.version && JSON.stringify(raw.data) !== JSON.stringify(doc.data) && confirm('Có thay đổi chưa kịp lưu lên máy chủ từ lần trước. Khôi phục?')) { doc.data = raw.data; doc.number = raw.number; changed(); }
    } catch {}

    // --- các ô nhập ---
    const hintEls = [];
    function hints() { hintEls.forEach((f) => f()); }
    const get = (path) => path.reduce((o, k) => (o == null ? o : o[k]), doc.data);
    const set = (path, v) => { let o = doc.data; path.slice(0, -1).forEach((k) => { if (o[k] == null) o[k] = {}; o = o[k]; }); o[path[path.length - 1]] = v; changed(); };
    function control(type, path, ph) {
      const v = get(path) ?? '';
      const common = { disabled: !editable, on: { input: (e) => set(path, e.target.value) } };
      if (type === 'area') return h('textarea', { ...common, value: v, placeholder: ph });
      const t = { dt: 'datetime-local', date: 'date', time: 'time', num: 'number', text: 'text' }[type] || 'text';
      return h('input', { ...common, type: t, value: v, step: type === 'num' ? 'any' : null, placeholder: ph });
    }
    const fieldBox = (k) => { const ty = R.fieldType(k); return h('div', { class: 'fld' + (ty === 'area' ? ' full' : '') }, h('label', {}, R.fieldLabel(k)), control(ty, ['f', k], k === 'ket_luan' && tpl.conclusion_fixed ? tpl.conclusion_fixed : '')); };

    function gridEditor(tb) {
      const wrap = h('div', { class: 'gridedit' });
      const draw = () => {
        const rows = get(['t', tb.id]) || [];
        wrap.replaceChildren(h('table', {}, h('tr', {}, tb.columns.map((c) => h('th', {}, c)), editable ? h('th', {}) : null),
          rows.map((r, ri) => h('tr', {}, tb.columns.map((c, ci) => h('td', {}, h('input', { type: 'text', value: r[ci] || '', disabled: !editable, on: { input: (e) => { r[ci] = e.target.value; changed(); } } }))),
            editable ? h('td', {}, h('button', { class: 'btn alt sm', on: { click: () => { rows.splice(ri, 1); changed(); draw(); } } }, '✕')) : null))));
      };
      draw();
      const addRow = () => { const rows = get(['t', tb.id]); rows.push(tb.columns.map((c) => (R.stt(c) ? String(rows.length + 1) : ''))); changed(); draw(); };
      const extra = [];
      if (tb.auto_from && editable) extra.push(h('button', { class: 'btn alt sm', on: { click: async () => {
        try {
          const src = await api('GET', `/projects/${proj.id}/print?templates=${tb.auto_from}`);
          const rows = src.map((s, i) => { const f = s.data.f || {}; const tot = ((s.data.t || {}).xe_be_tong || []).reduce((a, r) => a + (parseFloat(r[4]) || 0), 0);
            return [String(i + 1), f.so_hieu_coc || '', f.truc_vi_tri || '', f.duong_kinh_tk || '', f.chieu_sau_tk || '', '', f.cao_do_mui_coc_tk || '', f.ngay_thi_cong || '', '', f.long_thep_dai || '', f.tong_kl_theo_phieu_m3 || (tot ? String(tot) : ''), '']; });
          doc.data.t[tb.id] = rows; changed(); draw(); toast(`Đã lấy ${rows.length} cọc từ nhật ký.`);
        } catch (e) { fail(e); } } } }, 'Lấy từ nhật ký cọc'));
      return h('div', { style: 'margin-bottom:14px' }, h('h3', {}, R.tbTitle(tpl, tb)), wrap,
        editable ? h('div', { class: 'bar', style: 'margin-top:6px' }, h('button', { class: 'btn alt sm', on: { click: addRow } }, 'Thêm dòng'), extra) : null);
    }

    const sections = [];
    const numIn = h('input', { type: 'text', value: doc.number, disabled: !editable, placeholder: 'Ví dụ 01/BBNT', on: { input: (e) => { doc.number = e.target.value; changed(); } } });
    sections.push(h('div', { class: 'card' }, h('div', { class: 'grid2' }, h('div', { class: 'fld' }, h('label', {}, 'Số biên bản'), numIn),
      (tpl.fields || []).filter((k) => k !== 'so' && !['ket_luan', 'y_kien', 'kien_nghi'].includes(k)).map(fieldBox))));
    if ((tpl.parties || []).length) sections.push(h('div', { class: 'card' }, h('h3', {}, 'Thành phần tham gia'), tpl.parties.map((pa) => {
      const arr = () => doc.data.parties[pa.role];
      const box = h('div');
      const draw = () => box.replaceChildren(arr().map((x, i) => h('div', { class: 'person' },
        h('input', { type: 'text', placeholder: 'Ông (Bà)', value: x.ho_ten, disabled: !editable, on: { input: (e) => { x.ho_ten = e.target.value; changed(); } } }),
        h('input', { type: 'text', placeholder: 'Chức vụ', value: x.chuc_vu, disabled: !editable, on: { input: (e) => { x.chuc_vu = e.target.value; changed(); } } }),
        editable ? h('button', { class: 'btn alt sm', on: { click: () => { arr().splice(i, 1); changed(); draw(); } } }, '✕') : null)));
      draw();
      return h('div', { style: 'margin-bottom:10px' }, h('b', {}, `${pa.label}: ${R.projOrg(proj, pa.role) || '(chưa khai báo trong Thông tin dự án)'}`), box,
        editable ? h('button', { class: 'btn alt sm', on: { click: () => { arr().push({ ho_ten: '', chuc_vu: '' }); changed(); draw(); } } }, 'Thêm người') : null);
    })));
    if (!['nhat_ky', 'tong_hop', 'checklist', 'phu_luc'].includes(tpl.kind)) {
      const list = h('div', { class: 'stdbox' }); const extraIn = h('input', { type: 'text', placeholder: 'Thêm tiêu chuẩn khác, ví dụ TCVN 9115:2019', disabled: !editable });
      const draw = () => {
        const all = [...CAT.standards_in_samples.map((s) => s.code)]; (doc.data.std || []).forEach((c) => { if (!all.includes(c)) all.push(c); });
        list.replaceChildren(all.map((c) => { const s = CAT.standards_in_samples.find((x) => x.code === c); const on = (doc.data.std || []).includes(c);
          return h('label', {}, h('input', { type: 'checkbox', checked: on, disabled: !editable, on: { change: (e) => { const a = doc.data.std || (doc.data.std = []); if (e.target.checked) a.push(c); else a.splice(a.indexOf(c), 1); changed(); } } }),
            h('span', {}, c + (s ? ' – ' + s.title : ''), s && s.status === 'chua_kiem_tra' ? h('span', { class: 'warn small' }, '  chưa kiểm tra hiệu lực') : null)); }));
      };
      draw();
      sections.push(h('div', { class: 'card' }, h('h3', {}, 'Tiêu chuẩn, quy chuẩn viện dẫn'), list,
        editable ? h('div', { class: 'bar', style: 'margin-top:8px' }, h('div', { class: 'grow' }, extraIn), h('button', { class: 'btn alt sm', on: { click: () => { const v = extraIn.value.trim(); if (!v) return; (doc.data.std || (doc.data.std = [])).push(v); extraIn.value = ''; changed(); draw(); } } }, 'Thêm')) : null));
    }
    (tpl.tables || []).forEach((tb) => sections.push(h('div', { class: 'card' }, gridEditor(tb))));
    for (const r of tpl.rules || []) {
      const el = h('p', { class: 'small' }); hintEls.push(() => {
        const ci = (tpl.tables.find((x) => x.id === r.table).columns).indexOf(r.column);
        const sum = (doc.data.t[r.table] || []).reduce((a, row) => a + (parseFloat(row[ci]) || 0), 0), want = parseFloat(doc.data.f[r.equals_field]);
        el.className = 'small ' + (isNaN(want) || Math.abs(sum - want) < 0.005 ? 'muted' : 'warn');
        el.textContent = `Tổng ${r.column}: ${Math.round(sum * 100) / 100}` + (isNaN(want) ? '' : Math.abs(sum - want) < 0.005 ? ' – khớp với tổng theo phiếu giao.' : ` – lệch so với tổng theo phiếu giao (${want}).`);
      }); sections.push(h('div', { class: 'card' }, el)); hints();
    }
    if (tpl.check_table) sections.push(h('div', { class: 'card' }, h('h3', {}, 'Nội dung kiểm tra'), h('div', { class: 'gridedit' }, h('table', {},
      h('tr', {}, tpl.check_table.columns.map((c) => h('th', {}, c))),
      tpl.check_table.rows.map((row, i) => h('tr', {}, h('td', { class: 'crit' }, i + 1), h('td', { class: 'crit' }, row),
        ['yc', 'kq'].map((k) => h('td', {}, h('input', { type: 'text', value: doc.data.check[i][k] || '', disabled: !editable, on: { input: (e) => { doc.data.check[i][k] = e.target.value; changed(); } } }))),
        h('td', {}, h('select', { disabled: !editable, on: { change: (e) => { doc.data.check[i].dg = e.target.value; changed(); } } }, ['', 'Đạt', 'Không đạt', 'Không áp dụng'].map((o) => h('option', { value: o, selected: o === doc.data.check[i].dg }, o))))))))));
    if (tpl.kind === 'checklist') sections.push(h('div', { class: 'card' }, h('div', { class: 'gridedit' }, h('table', {},
      h('tr', {}, tpl.columns.map((c) => h('th', {}, c))),
      tpl.rows.map((row, i) => { const c = doc.data.hs[i]; return h('tr', {}, h('td', { class: 'crit' }, i + 1), h('td', { class: 'crit' }, row),
        ['co', 'kad'].map((k) => h('td', { style: 'text-align:center' }, h('input', { type: 'checkbox', checked: !!c[k], disabled: !editable, style: 'width:auto', on: { change: (e) => { c[k] = e.target.checked; changed(); } } }))),
        h('td', {}, h('input', { type: 'text', value: c.ghi || '', disabled: !editable, on: { input: (e) => { c.ghi = e.target.value; changed(); } } }))); })))));
    const tail = [];
    for (const k of ['y_kien', 'kien_nghi', 'ket_luan']) if ((tpl.fields || []).includes(k)) tail.push(fieldBox(k));
    if (tpl.conclusion_options) {
      tail.push(h('div', { class: 'fld full' }, h('label', {}, 'Kết luận'), h('div', { class: 'opts' }, Object.entries(R.CONC).map(([k, v]) => h('label', {}, h('input', { type: 'radio', name: 'concl', checked: doc.data.concl === k, disabled: !editable, on: { change: () => { doc.data.concl = k; changed(); } } }), v)))));
      tail.push(h('div', { class: 'fld full' }, h('label', {}, 'Ghi chú kết luận (điều kiện kèm theo nếu có)'), control('area', ['concl_note'])));
    }
    if (tail.length) sections.push(h('div', { class: 'card' }, h('div', { class: 'grid2' }, tail)));

    // --- xem trước / chuyển trạng thái ---
    const form = h('div', {}, sections);
    const preview = h('div', { class: 'preview', hidden: true });
    let showPrev = false;
    const togglePrev = () => { showPrev = !showPrev; if (showPrev) preview.innerHTML = R.renderDoc(tpl, doc, proj, CAT); form.hidden = showPrev; preview.hidden = !showPrev; pvBtn.textContent = showPrev ? 'Quay lại nhập liệu' : 'Xem trước'; };
    const pvBtn = h('button', { class: 'btn alt', on: { click: togglePrev } }, 'Xem trước');
    const acts = [pvBtn,
      h('button', { class: 'btn alt', on: { click: () => printLimited(R.renderDoc(tpl, doc, proj, CAT)) } }, 'In / Lưu PDF')];
    acts.splice(1, 0, h('button', { class: 'btn', on: { click: () => ME.guest ? needLogin() : exportDocs(proj, [{ tpl, doc }], slug(tpl.code + '-' + (doc.number || ''))) } }, 'Tải file Word'));
    if (editable) acts.push(h('button', { class: 'btn alt', on: { click: async () => { if (!confirm('Xóa biên bản này?')) return; try { dirty = false; await api('DELETE', '/documents/' + id); location.hash = `#/p/${proj.id}/docs`; } catch (e) { fail(e); } } } }, 'Xóa'));

    shell(h('div', {},
      h('div', { class: 'editor-head' }, h('div', { class: 'bar' }, h('a', { href: `#/p/${proj.id}/docs` }, '← ' + proj.name), h('span', { class: 'grow' }), editable ? badge : h('span', { class: 'muted small' }, 'Chỉ đọc')),
        h('h2', { style: 'margin:0 0 8px' }, tpl.code + ' · ' + tpl.name), h('div', { class: 'bar' }, acts)),
      banner, form, preview, ME.guest ? null : await commentsBox(proj.id, id)), 'projects');
  }

  // ---------- người dùng và tài khoản ----------
  async function tempPassword(u) {
    if (!confirm(`Cấp mật khẩu tạm cho ${u.email}?\nMật khẩu cũ sẽ mất hiệu lực và các thiết bị bị đăng xuất.`)) return;
    try {
      const r = await api('POST', `/users/${u.id}/temp-password`);
      const text = `Email: ${r.email}\nMật khẩu tạm: ${r.password}\nĐăng nhập xong, vào Tài khoản → Đổi mật khẩu.`;
      modal('Mật khẩu tạm', h('p', {}, r.email), h('p', {}, h('code', { style: 'font-size:20px;user-select:all' }, r.password)),
        h('p', { class: 'muted small' }, 'Chỉ hiện một lần. Gửi cho đúng chủ tài khoản.'),
        r.signed_out ? null : h('p', { class: 'err' }, 'Chưa đăng xuất được các phiên cũ. Hãy xóa phiên trong Supabase.'),
        h('button', { type: 'button', class: 'btn', on: { click: async () => { try { await navigator.clipboard.writeText(text); toast('Đã sao chép.'); } catch (e) { toast('Không sao chép được, hãy bôi đen mật khẩu.', true); } } } }, 'Sao chép'));
    } catch (e) { fail(e); }
  }
  async function usersPage() {
    if (!ME.manage_users) { location.hash = '#/projects'; return; }
    const users = await api('GET', '/users');
    shell(h('div', {}, h('h2', {}, 'Người dùng'),
      h('p', { class: 'muted small' }, 'Người dùng tự đăng ký ở màn hình đăng nhập (quên mật khẩu thì dùng "Quên mật khẩu" để nhận thư đặt lại). Quản trị khóa/mở khóa tại đây; quyền quản trị hệ thống khai báo ở biến ADMIN_EMAILS trên máy chủ.'),
      h('table', { class: 'list' }, h('tr', {}, h('th', {}, 'Họ tên'), h('th', {}, 'Email'), h('th', {}, 'Gói'), h('th', {}, 'Trạng thái'), h('th', {})),
        users.map((u) => h('tr', {}, h('td', {}, u.name), h('td', {}, u.email),
          h('td', {}, u.role === 'admin' ? 'Admin' : u.pro ? 'Pro' : 'Free'),
          h('td', {}, u.active ? 'Đang dùng' : 'Đã khóa'),
          h('td', {}, h('button', { class: 'btn alt sm', on: { click: async () => { try { await api('PATCH', '/users/' + u.id, { active: !u.active }); usersPage(); } catch (e) { fail(e); } } } }, u.active ? 'Khóa' : 'Mở khóa'),
            u.role === 'admin' ? null : [' ', h('button', { class: 'btn alt sm', on: { click: () => tempPassword(u) } }, 'Cấp mật khẩu tạm')]))))), 'users');
  }
  // Tài khoản / đổi mật khẩu: hộp thoại nổi (có nút ×), không che giao diện đang làm việc
  function accountPage() {
    if (ME.guest) return authPop('Tài khoản', h('div', {}, h('p', {}, 'Bạn đang dùng thử, chưa đăng nhập. Mọi chức năng lập hồ sơ đều dùng được, dữ liệu nằm trên trình duyệt này.'), h('p', { class: 'muted small' }, 'Đăng nhập để lưu đám mây, dùng nhiều thiết bị, làm việc nhiều người và phân vai trò. Dữ liệu dùng thử có thể chuyển lên tài khoản.'), h('a', { class: 'btn', href: '#/login' }, 'Đăng nhập / đăng ký')), null);
    const err = h('div', { class: 'err', role: 'alert' });
    const cur = h('input', { type: 'password', autocomplete: 'current-password', required: true }), nx = h('input', { type: 'password', autocomplete: 'new-password', required: true });
    const form = h('form', { on: { submit: async (e) => {
      e.preventDefault(); err.textContent = '';
      const pe = pwErr(nx.value); if (pe) { err.textContent = pe; return; }
      await working(form, 'Đang đổi…', async () => {
        try { await Auth.signIn(ME.email, cur.value); await Auth.setPassword(nx.value); closeAuth(); toast('Đã đổi mật khẩu.'); }
        catch (x) { err.textContent = x.message; }
      });
    } } },
      h('p', {}, `${ME.name} · ${ME.email}`),
      h('div', { class: 'fld' }, h('label', {}, 'Mật khẩu hiện tại'), cur), h('div', { class: 'fld', style: 'margin-top:10px' }, h('label', {}, 'Mật khẩu mới (≥ 8 ký tự, có chữ và số)'), nx), showPw(cur, nx),
      err, h('button', { class: 'btn', type: 'submit' }, 'Đổi mật khẩu'));
    authPop('Đổi mật khẩu', form, null);
  }

  // ---------- định tuyến ----------
  // Danh mục biểu mẫu là file tĩnh trên CDN (giống hệt /api/catalog): không phải chờ máy chủ API
  async function loadCatalog() {
    try { const r = await fetch('/data/bieu-mau-nghiem-thu.json'); if (r.ok) return await r.json(); } catch { /* lấy từ API */ }
    return api('GET', '/catalog');
  }
  // Xác nhận lại hồ sơ (quyền, gói) sau khi đã hiện trang bằng bản lưu
  async function refreshMe() {
    const uid = uidNow();
    try {
      const u = (await send('GET', '/auth/me', undefined, true)).user;
      if (uid !== uidNow()) return;
      writeStore({ me: u });
      const changed = JSON.stringify(u) !== JSON.stringify(ME);
      if (ME && changed) { ME = u; redraw(); }
    } catch (e) { if (e.status === 403) { dropCache(true); ME = null; route(); } }
  }
  let shown = null;   // địa chỉ của giao diện đang hiển thị bên dưới
  const authKind = () => (/^#\/(login|signup|account)$/.test(location.hash) ? location.hash.slice(2) : '');
  const openAuth = (kind) => (kind === 'signup' ? signupPage() : kind === 'account' ? accountPage() : loginPage());
  async function route() {
    closeAcct();
    // Đang xem một trang: chỉ mở hộp thoại, giữ nguyên trang phía sau
    const kind = authKind();
    if (kind && ME && shown !== null && (kind === 'account' ? isGuest() === !!ME.guest : isGuest() && ME.guest)) {
      history.replaceState(null, '', shown || location.pathname + location.search);
      return openAuth(kind);
    }
    if (cleanup) { const done = cleanup; cleanup = null; await done(); }
    printRoot.innerHTML = '';
    setTitle();
    const parts = (location.hash || '#/new').slice(2).split('/');
    let pre = null;
    try {
      await Auth.ready;
      const catP = CAT ? null : loadCatalog();   // tải song song với /auth/me
      if (catP) catP.catch(() => {});
      if (parts[0] === 'reset') return resetPage();
      if (isGuest()) {
        ME = QLLocal.me;   // chưa đăng nhập: dùng thử
      } else {
        if (!ME || ME.guest) {
          const saved = readStore();
          if (saved && saved.me && saved.uid === uidNow()) {   // đã đăng nhập lần trước: hiện ngay, kiểm tra ngầm
            ME = saved.me; cacheUid = saved.uid;
            if (saved.projects) cache.set('/projects', { t: Date.now() - 4000, p: Promise.resolve(saved.projects) });
            refreshMe();
          }
        }
        if (!ME || ME.guest) {
          if (!parts[1] && (parts[0] === 'projects' || parts[0] === 'login')) prefetch('/projects');
          // Mở thẳng dự án/biên bản: tải dữ liệu song song với /auth/me, bớt 1 lượt chờ
          if (parts[1] && (parts[0] === 'p' || parts[0] === 'd')) {
            pre = api('GET', parts[0] === 'p' ? '/projects/' + parts[1] : '/documents/' + parts[1] + '?include=project');
            pre.catch(() => {});
          }
          try { ME = (await api('GET', '/auth/me')).user; writeStore({ me: ME }); }
          catch (x) {   // giữ phiên đăng nhập để bấm "Thử lại" không phải nhập lại mật khẩu (401 đã được api() đăng xuất)
            ME = null;
            return authCard('Không đăng nhập được', h('div', {}, h('p', { class: 'err' }, x.message), h('button', { type: 'button', class: 'btn', on: { click: () => route() } }, 'Thử lại')),
              h('a', { href: '#/login', on: { click: async (e) => { e.preventDefault(); await Auth.signOut(); location.hash = '#/login'; route(); } } }, 'Về đăng nhập'));
          }
        }
        if (parts[0] === 'login' || parts[0] === 'signup') { location.hash = afterLogin(); return; }
      }
      if (!CAT) { CAT = await catP; CAT.groups = [...new Set(CAT.templates.map((t) => t.group))]; }
      if (parts[0] === 'account' || (isGuest() && (parts[0] === 'login' || parts[0] === 'signup'))) {   // mở thẳng địa chỉ hộp thoại: dựng giao diện chính trước
        await draftPage(); shown = '#/new';
        history.replaceState(null, '', shown);
        return openAuth(parts[0]);
      }
      shown = location.hash;
      checkInvites();
      if (!parts[0] || parts[0] === 'new') return await draftPage();
      if ((parts[0] === 'p' || parts[0] === 'd') && parts[1]) {
        const members = parts[0] === 'p' && parts[2] === 'members';
        if (members) { parts[2] = 'sheet'; shown = '#/' + parts.join('/'); history.replaceState(null, '', shown); }
        if (parts[0] === 'p') await projectPage(parts[1], parts[2] || 'sheet', pre); else await docPage(parts[1], pre);
        if (members) membersModal(parts[1]);
        restored = '';
        return saveLast('#/' + parts.join('/'));
      }
      if (parts[0] === 'users' && !ME.guest) return await usersPage();
      return await projectsPage();
    } catch (e) {
      if (e.status === 401) return;
      if (!kicked(e) && restored === '#/' + parts.join('/') && (e.status === 403 || e.status === 404)) { restored = ''; saveLast(''); location.hash = '#/projects'; return; }
      root.replaceChildren(h('div', { class: 'wrap' }, h('div', { class: 'card' }, h('p', { class: 'err' }, e.message), h('a', { href: '#/projects' }, 'Về danh sách dự án'))));
    }
  }
  window.addEventListener('hashchange', route);
  Auth.onChange((ev, ses) => {
    if (ev === 'PASSWORD_RECOVERY') location.hash = '#/reset';
    // SIGNED_IN được phát lại mỗi lần quay về tab: chỉ đặt lại khi đăng xuất hoặc đổi người dùng, và vẽ lại ngay
    if (ev === 'SIGNED_OUT') dropCache(true);
    if (ME && !ME.guest && (ev === 'SIGNED_OUT' || (ev === 'SIGNED_IN' && ses && ses.user && ses.user.id !== ME.id))) { ME = null; setTimeout(() => { if (!ME) route(); }, 0); }
  });
  // Mở web (không chỉ định trang cụ thể): vào lại dự án đang làm gần nhất
  Auth.ready.then(() => {
    const last = /^(#\/?(new|projects)?)?$/.test(location.hash) ? readLast() : '';
    if (last) { history.replaceState(null, '', last); restored = last; }
  }).catch(() => { /* route() tự báo lỗi */ }).then(route);
})();
