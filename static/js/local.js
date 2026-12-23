// Chế độ DÙNG THỬ: chưa đăng nhập vẫn dùng đủ chức năng; dữ liệu lưu ngay trên trình duyệt này (localStorage).
// Cùng "hợp đồng" với API máy chủ (app/routers/api.py) để giao diện dùng chung một đường code.
// Đăng nhập (tài khoản) mới có: lưu đám mây, nhiều người cùng làm, phân vai trò từng bên.
(function () {
  const KEY = 'qlcl_local_v1';
  const FREE = { projects: 2, pages: 10, exports: 3 };   // giới hạn bản miễn phí (khớp app/core/license.py)
  const PARTIES = ['quan_tri', 'cdt', 'tvqlda', 'tvtk', 'tvgs', 'nttc', 'tn', 'xem'];
  let mem = null, cat = null;     // mem: dự phòng khi trình duyệt chặn localStorage

  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : 'id-' + Date.now().toString(36) + Math.random().toString(36).slice(2));
  const now = () => new Date().toISOString();
  const bad = (status, msg, extra) => Object.assign(new Error(msg), { status, body: Object.assign({ error: msg }, extra || {}) });
  function load() {
    if (mem) return mem;
    try { const s = JSON.parse(localStorage.getItem(KEY) || 'null'); if (s && s.projects && s.docs) return s; } catch (e) { /* hỏng/bị chặn */ }
    return { projects: [], docs: [] };
  }
  function save(s) {
    try { localStorage.setItem(KEY, JSON.stringify(s)); mem = null; }
    catch (e) { mem = s; throw bad(507, 'Trình duyệt không lưu được dữ liệu dùng thử (hết dung lượng hoặc đang ở chế độ ẩn danh). Hãy tải bản sao lưu hoặc đăng nhập.'); }
  }
  const clone = (x) => JSON.parse(JSON.stringify(x));

  async function catalog() {
    if (!cat) { const r = await fetch('/data/bieu-mau-nghiem-thu.json'); if (!r.ok) throw bad(500, 'Không tải được danh mục biểu mẫu.'); cat = await r.json(); }
    return cat;
  }
  const ME = { id: 'local', email: '', name: 'Khách (dùng thử)', role: 'user', active: true, guest: true };

  const nat = (s) => String(s).match(/\d+|\D+/g) || [];
  function natCmp(a, b) {
    const x = nat(a), y = nat(b);
    for (let i = 0; i < Math.min(x.length, y.length); i++) {
      const dx = /^\d+$/.test(x[i]), dy = /^\d+$/.test(y[i]);
      if (dx && dy) { if (+x[i] !== +y[i]) return +x[i] - +y[i]; } else if (dx !== dy) return dx ? -1 : 1; else if (x[i].toLowerCase() !== y[i].toLowerCase()) return x[i].toLowerCase() < y[i].toLowerCase() ? -1 : 1;
    }
    return x.length - y.length;
  }
  function docOut(d, full) {
    const f = (d.data && d.data.f) || {};
    const label = f.doi_tuong_coc_so ? 'Cọc ' + f.doi_tuong_coc_so : f.so_hieu_coc ? 'Cọc ' + f.so_hieu_coc
      : f.cong_viec_nghiem_thu || f.doi_tuong_nghiem_thu || f.ten_cong_viec || f.ten_vat_lieu || f.doi_tuong_lay_mau || '';
    const o = { id: d.id, project_id: d.project_id, template_code: d.template_code, number: d.number, version: d.version,
      updated_at: d.updated_at, created_at: d.created_at, updated_by_name: ME.name, label };
    if (full) o.data = clone(d.data);
    return o;
  }
  const projOut = (p) => ({ id: p.id, name: p.name, data: clone(p.data), updated_at: p.updated_at, party: 'quan_tri', can_edit: true });
  const needLogin = () => bad(403, 'Thêm/đổi thành viên cần đăng nhập tài khoản (chế độ dùng thử chỉ có một người dùng).');

  async function handle(method, url, body) {
    const C = await catalog();
    const TPL = Object.fromEntries(C.templates.map((t) => [t.code, t]));
    const [path, qs] = url.split('?'); const q = new URLSearchParams(qs || ''); const p = path.split('/').filter(Boolean);
    const S = load();
    const proj = (id) => { const x = S.projects.find((y) => y.id === id && !y.deleted); if (!x) throw bad(404, 'Không tìm thấy dự án.'); return x; };
    const doc = (id) => { const x = S.docs.find((y) => y.id === id && !y.deleted); if (!x) throw bad(404, 'Không tìm thấy biên bản.'); return x; };
    const live = (pid) => S.docs.filter((d) => d.project_id === pid && !d.deleted);
    body = body || {};

    if (p[0] === 'catalog') return C;
    if (p[0] === 'export-slot') {
      const day = new Date(Date.now() + 7 * 36e5).toISOString().slice(0, 10);   // ngày theo giờ VN
      let u = {}; try { u = JSON.parse(localStorage.getItem('qlcl_export') || '{}'); } catch (e) { /* bỏ qua */ }
      const n = u.day === day ? u.n : 0;
      if (n >= FREE.exports) throw bad(402, `Bản miễn phí chỉ được xuất/in ${FREE.exports} lần mỗi ngày (đã hết lượt hôm nay).`);
      try { localStorage.setItem('qlcl_export', JSON.stringify({ day, n: n + 1 })); } catch (e) { /* bị chặn */ }
      return { max_pages: FREE.pages, left: FREE.exports - n - 1 };
    }
    if (p[0] === 'auth' && p[1] === 'me') return { user: ME };

    if (p[0] === 'projects') {
      if (p.length === 1) {
        if (method === 'GET') return S.projects.filter((x) => !x.deleted).sort((a, b) => (a.updated_at < b.updated_at ? 1 : -1)).map(projOut);
        const name = String(body.name || '').trim(); if (!name) throw bad(400, 'Nhập tên dự án.');
        if (S.projects.filter((y) => !y.deleted).length >= FREE.projects) throw bad(402, `Bản miễn phí chỉ được ${FREE.projects} dự án. Mua bản quyền để không giới hạn.`);
        const t = now(), x = { id: uid(), name, data: body.data || {}, created_at: t, updated_at: t, deleted: 0 };
        S.projects.push(x); save(S); return projOut(x);
      }
      const x = proj(p[1]);
      if (p.length === 2) {
        if (method === 'GET') return projOut(x);
        if (method === 'PUT') { const name = String(body.name || '').trim(); if (!name) throw bad(400, 'Nhập tên dự án.'); const bang = x.data.bang; x.name = name; x.data = { ...(body.data || {}) }; delete x.data.bang; if (bang) x.data.bang = bang; x.updated_at = now(); save(S); return projOut(x); }
        if (method === 'DELETE') { x.deleted = 1; x.updated_at = now(); save(S); return { ok: true }; }
      }
      if (p[2] === 'sheets' && method === 'PUT') {
        const ver = (x.data.bang && x.data.bang.v) || 0;
        if (body.version !== ver) throw bad(409, 'Bảng tính vừa được sửa ở tab khác. Tải lại trang để xem bản mới nhất.');
        x.data.bang = Object.assign(clone(body.bang), { v: ver + 1 }); x.updated_at = now(); save(S);
        return { version: ver + 1 };
      }
      if (p[2] === 'templates') {
        const all = x.mau || (x.mau = {});
        if (method === 'GET' && !p[3]) return Object.entries(all).map(([code, m]) => ({ code, name: m.name }));
        if (method === 'PUT') { if (!TPL[p[3]] && !['MAU-BBHT', 'MAU-BBXLHT', 'MAU-NKTC'].includes(p[3])) throw bad(400, 'Biểu mẫu không hợp lệ.'); all[p[3]] = { name: String(body.name || '').slice(0, 200), content: body.content }; save(S); return { ok: true }; }
        if (method === 'DELETE') { delete all[p[3]]; save(S); return { ok: true }; }
        if (!all[p[3]]) throw bad(404, 'Chưa có mẫu.');
        return { code: p[3], ...all[p[3]] };
      }
      if (p[2] === 'members') {
        if (method === 'GET') return [{ id: 'local', name: ME.name, email: '(chưa đăng nhập)', party: 'quan_tri' }];
        throw needLogin();
      }
      if (p[2] === 'documents') {
        if (method === 'GET') return live(x.id).sort((a, b) => (a.created_at < b.created_at ? -1 : 1)).map((d) => docOut(d));
        const tpl = TPL[body.template_code];
        if (!tpl || tpl.kind === 'chi_muc_danh_muc') throw bad(400, 'Biểu mẫu không hợp lệ hoặc chưa có thân biểu.');
        const t = now(), d = { id: uid(), project_id: x.id, template_code: tpl.code, number: String(body.number || '').slice(0, 80), data: body.data || {}, version: 1, created_at: t, updated_at: t, deleted: 0 };
        S.docs.push(d); save(S); return docOut(d, true);
      }
      if (p[2] === 'print') {
        const codes = q.get('templates') ? q.get('templates').split(',') : null;
        let rows = live(x.id);
        if (codes) rows = rows.filter((d) => codes.includes(d.template_code));
        if (q.get('from')) rows = rows.filter((d) => d.updated_at >= q.get('from'));
        if (q.get('to')) rows = rows.filter((d) => d.updated_at <= q.get('to') + 'T23:59:59.999Z');
        const order = C.templates.map((t) => t.code);
        rows.sort((a, b) => (order.indexOf(a.template_code) - order.indexOf(b.template_code)) || natCmp(a.number, b.number) || natCmp(a.created_at, b.created_at));
        return rows.map((d) => docOut(d, true));
      }
      if (p[2] === 'export') return exportOf(S, x);
    }

    if (p[0] === 'documents' && p[1]) {
      const d = doc(p[1]); proj(d.project_id);
      if (p.length === 2) {
        if (method === 'GET') return Object.assign(docOut(d, true), { party: 'quan_tri' });
        if (method === 'DELETE') { d.deleted = 1; d.updated_at = now(); save(S); return { ok: true }; }
        if (method === 'PUT') {
          const ver = parseInt(body.version, 10); if (!Number.isFinite(ver)) throw bad(400, 'Thiếu số phiên bản.');
          if (!body.data || typeof body.data !== 'object') throw bad(400, 'Thiếu dữ liệu biên bản.');
          if (d.version !== ver) throw bad(409, 'Biên bản vừa được sửa ở tab khác. Tải lại để xem bản mới nhất.', { current: docOut(d, true) });
          d.number = String(body.number || '').slice(0, 80); d.data = body.data; d.version = ver + 1; d.updated_at = now(); save(S);
          return { version: d.version, updated_at: d.updated_at };
        }
      }
    }
    throw bad(404, 'Chức năng không có ở chế độ dùng thử.');
  }

  function exportOf(S, x) {
    const t = now();
    return { exported_at: t, project: { id: x.id, name: x.name, data: clone(x.data) },
      documents: S.docs.filter((d) => d.project_id === x.id && !d.deleted).sort((a, b) => (a.created_at < b.created_at ? -1 : 1)).map((d) => docOut(d, true)) };
  }

  window.QLLocal = {
    me: ME, handle,
    count: () => load().projects.filter((x) => !x.deleted).length,
    // Dữ liệu dùng thử để chuyển lên tài khoản: [{project, documents}]
    dump: () => { const S = load(); return S.projects.filter((x) => !x.deleted).map((x) => exportOf(S, x)); },
    clear: () => { try { localStorage.setItem(KEY + '_backup', localStorage.getItem(KEY) || ''); localStorage.removeItem(KEY); } catch (e) { /* bỏ qua */ } mem = null; },
    PARTIES,
  };
})();
