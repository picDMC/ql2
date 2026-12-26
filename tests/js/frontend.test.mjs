// Test frontend: nạp đúng các file trong static/ vào trình duyệt giả (jsdom), không cần mạng hay máy chủ.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { JSDOM, VirtualConsole } from 'jsdom';

const read = (p) => readFileSync(new URL('../../static/' + p, import.meta.url), 'utf8');

function browser(files, setup) {
  const errors = [], vc = new VirtualConsole();
  vc.on('jsdomError', (e) => { if (!/Not implemented/.test(e.message)) errors.push(e.message); });
  const { window: w } = new JSDOM('<!doctype html><div id="app"></div><div id="printRoot"></div>', { url: 'https://hscl.test/', runScripts: 'outside-only', pretendToBeVisual: true, virtualConsole: vc });
  w.fetch = async (u) => ({ ok: true, json: async () => JSON.parse(read(String(u).replace(/^\//, ''))) });
  Object.assign(w, { TextEncoder, TextDecoder });   // jsdom chưa có sẵn
  if (setup) setup(w);
  for (const f of files) w.eval(read(f));
  return { w, errors };
}

test('đăng nhập: sai mật khẩu báo lỗi tiếng Việt, đúng thì qua', async () => {
  const { w } = browser(['js/auth.js'], (w) => {
    w.QLCL_SUPABASE_URL = 'https://abc.supabase.co'; w.QLCL_SUPABASE_KEY = 'k';
    w.supabase = { createClient: () => ({ auth: {
      onAuthStateChange() {}, getSession: async () => ({ data: { session: null } }),
      signInWithPassword: async ({ password }) => (password === 'dung1234' ? { data: {} } : { error: { message: 'Invalid login credentials' } }),
    } }) };
  });
  await assert.rejects(w.QLAuth.signIn('a@b.vn', 'sai'), /Email hoặc mật khẩu không đúng/);
  await w.QLAuth.signIn('a@b.vn', 'dung1234');
});

test('lưu bảng tính (dùng thử): tăng phiên bản, chặn ghi đè bản cũ', async () => {
  const { w } = browser(['js/local.js']);
  const api = (m, u, b) => w.QLLocal.handle(m, u, b);
  const p = await api('POST', '/projects', { name: 'P', data: {} });
  const bang = { tiendo: [], vatlieu: [{ ten: 'Thép' }] };
  assert.equal((await api('PUT', `/projects/${p.id}/sheets`, { version: 0, bang })).version, 1);
  await assert.rejects(api('PUT', `/projects/${p.id}/sheets`, { version: 0, bang }), (e) => e.status === 409);
  assert.equal((await api('GET', `/projects/${p.id}`)).data.bang.vatlieu[0].ten, 'Thép');
});

test('xuất Word: đủ trang và cắt đúng giới hạn', () => {
  const { w } = browser(['js/word.js']);
  const html = [1, 2, 3].map((i) => `<section class="sheet"><p>Trang ${i}</p></section>`).join('');
  const out = w.QLWord.build(html);
  assert.match(out, /Trang 3/);
  assert.equal(out.match(/<br clear="all"/g).length, 2);
  const cut = w.QLWord.limit(html, 2);
  assert.equal(cut.total, 3);
  assert.doesNotMatch(cut.html, /Trang 3/);
});

test('mở web (khách): dựng được bảng tính, không lỗi script', async () => {
  const order = ['js/auth.js', 'js/local.js', 'js/word.js', 'js/render.js', 'js/word-template.js', 'js/word-ui.js', 'js/coc-nhoi.js', 'js/sheets.js', 'js/app.js'];
  const { w, errors } = browser(order);
  for (let i = 0; i < 100 && !w.document.querySelector('.xl-page'); i++) await new Promise((ok) => setTimeout(ok, 50));
  assert.ok(w.document.querySelector('.xl-page'), w.document.getElementById('app').textContent.slice(0, 200));
  assert.deepEqual(errors, []);
  w.close();
});

test('hai người cùng sửa: gộp khi khác dòng, trùng dòng hoặc cùng chèn/xóa thì phải hỏi', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']);
  const { mergeRows, mergeKeys } = w.QLSheets, row = (s) => ({ ten: s }), names = (x) => x && x.out.map((r) => r.ten).join('');
  const go = (a, b, c) => names(mergeRows([...a].map(row), [...b].map(row), [...c].map(row)));
  assert.equal(go('ABC', 'XBC', 'ABY'), 'XBY');        // mỗi người một dòng
  assert.equal(go('ABC', 'XBC', 'YBC'), null);         // cùng một dòng
  assert.equal(go('ABC', 'AXBC', 'ABCY'), 'AXBCY');    // chèn giữa + thêm cuối
  assert.equal(go('ABC', 'ABCX', 'YABC'), 'YABCX');
  assert.equal(go('ABC', 'ABCX', 'ABCY'), 'ABCXY');    // cùng thêm cuối: giữ cả hai
  assert.equal(go('ABC', 'BC', 'ABY'), null);          // xóa dòng trên, người kia sửa dòng dưới: không gộp nhầm
  assert.equal(go('ABCD', 'ABD', 'XBCD'), 'XBD');
  assert.equal(go('ABCD', 'ABD', 'XABCD'), null);
  const auto = mergeRows([{ ten: 'A', stt: '1', ngay_lm: '1', _d: '1' }], [{ ten: 'A', stt: '2', ngay_lm: '2', _d: '2' }], [{ ten: 'B', stt: '1', ngay_lm: '1', _d: '1' }], true);
  assert.equal(names(auto), 'B');                      // STT, ngày tự điền không tính là sửa
  assert.equal(JSON.stringify(mergeKeys({ a: 1, b: 1 }, { a: 2, b: 1 }, { a: 1, c: 3 })), JSON.stringify({ out: { a: 2, c: 3 }, got: true }));
  assert.equal(mergeKeys({ a: 1 }, { a: 2 }, { a: 3 }), null);
});

test('nhập dự toán: tách vật liệu, tính ngày theo nhân công, ra nhật ký có nhân lực và máy', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), Q = w.QLSheets;
  const res = (kind, code, name, unit, qty) => ({ kind, code, name, unit, qty });
  const work = (code, name, unit, qty, list) => ({ code, name, unit, qty, res: list });
  const est = { project: 'Nhà A', parts: [
    { name: 'MÓNG', works: [
      work('AF.31214', 'Đổ bê tông bằng máy bơm, bê tông móng, đá 1x2, mác 350', 'm3', 150, [res('vl', 'V1', 'Vữa XMPCB40, cát vàng, đá 1x2 M350', 'm3', 152), res('nc', 'N2', 'Nhân công nhóm 2', 'công', 60), res('m', 'M1', 'Máy bơm bê tông 50 m3/h', 'ca', 5)]),
      work('AF.61120', 'Cốt thép móng, đường kính <= 18mm', 'tấn', 12, [res('vl', 'V2', 'Thép tròn D<=18mm', 'kg', 12240), res('vl', 'V3', 'Dây thép', 'kg', 180), res('nc', 'N2', 'Nhân công nhóm 2', 'công', 100)]),
    ] },
    { name: 'THÂN', works: [work('AE.22220', 'Xây tường thẳng, chiều dày 20cm, vữa XM mác 75', 'm3', 40, [res('vl', 'V4', 'Gạch rỗng', 'viên', 20000), res('vl', 'V5', 'Xi măng PCB40', 'kg', 3000), res('nc', 'N3', 'Nhân công nhóm 3', 'công', 80)])] },
  ] };
  const plan = { ...Q.splitPlan(est.parts, '2026-03-01', '2026-08-31'), '': { bd: '2026-03-01', kt: '2026-08-31', nguoi: '10' } }, rows = Q.estimateRows(est), mats = [];
  const run = () => { Q.renumber(rows); Q.autoFill(rows, plan); Q.syncMaterials(rows, mats, plan); };
  run();
  const at = (ten) => rows.find((r) => String(r.ten).includes(ten)), kind = (list, k) => list.filter((r) => r.loai === 'vl' && Q.classOf(r) === k).map((r) => r.ten).join('|');
  const steel = at('Cốt thép móng'), pour = at('Đổ bê tông'), brick = at('Xây tường');
  assert.deepEqual([steel.so_ngay_tc, pour.so_ngay_tc, brick.so_ngay_tc], ['10', '6', '8']);   // tổng công / 10 người
  assert.ok(pour.ngay_lm > steel.ngay_kt, 'đổ bê tông sau khi xong cốt thép');
  assert.ok(brick.ngay_lm > plan['MÓNG'].kt && brick.ngay_cv <= '2026-08-31', 'hạng mục sau nối tiếp hạng mục trước');
  assert.equal(at('Bê tông M350').so_mau, '2');            // 152 m3, móng 100 m3/tổ
  assert.match(kind(rows, 'ht'), /^Bê tông M350.*\|Vữa xi măng M75/);
  assert.equal(kind(mats, 'dv'), 'Thép tròn D<=18mm|Gạch rỗng|Xi măng PCB40');
  assert.equal(kind(mats, 'kn'), 'Dây thép');
  assert.ok(mats[0].ngay_cv <= steel.ngay_lm && mats[0].ngay_lm < mats[0].ngay_cv, 'vật liệu nghiệm thu trước khi dùng');
  const before = JSON.stringify([rows, mats]); run();
  assert.equal(JSON.stringify([rows, mats]), before);         // tính lại không đổi kết quả
  steel.nguoi = '20'; run();
  assert.equal(steel.so_ngay_tc, '5');                         // sửa số người thì đổi số ngày
  const { items, missing } = Q.diaryDocs(rows, [], { data: { tien_do_tc: plan } }, null, mats), day = (d) => items.find((x) => x.doc.data.f.ngay_lap === d).doc.data.f;
  assert.equal(missing.length, 0); assert.equal(items.length, 184);
  assert.match(day(steel.ngay_lm).nhan_cong, /^Nhân công: 20 người/);
  assert.match(day(pour.ngay_lm).may_thi_cong, /Máy bơm bê tông 50 m3\/h: 1 máy/);
  assert.match(day(pour.ngay_lm).nghiem_thu, /Lấy mẫu hiện trường: Bê tông M350.*2 tổ mẫu/);
  assert.match(day(pour.ngay_cv).nghiem_thu, /Đổ bê tông/);
});

test('dự án cũ (không đặt số người mỗi tổ): giữ cách chia ngày như trước', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), Q = w.QLSheets;
  const rows = [{ ma: 'AF.1', ten: 'Đổ bê tông móng', dv: 'm3', kl: '10' }, { ten: 'Bê tông M250', dv: 'm3', kl: '10', loai: 'vl' }];
  Q.renumber(rows); Q.autoFill(rows, { '': { bd: '2026-01-01', kt: '2026-03-31' } });
  assert.equal(rows[0].so_ngay_tc, undefined);
  assert.equal(rows[1].ngay_lm, '2026-01-01');
});

// ---------- tự nhận diện file dự toán nhiều khuôn mẫu ----------
const WORKS = [['MÓNG', [['AF.31214', 'Đổ bê tông móng, đá 1x2, mác 350', 'm3', 150, [['vl', 'V1', 'Xi măng PCB40', 'kg', 380], ['nc', 'N2', 'Nhân công nhóm 2', 'công', 0.4], ['m', 'M112.1', 'Máy bơm bê tông', 'ca', 0.033]]],
  ['AF.61120', 'Công tác cốt thép móng', 'tấn', 12, [['vl', 'V2', 'Thép tròn D<=18mm', 'kg', 1020], ['nc', 'N2', 'Nhân công nhóm 2', 'công', 8.5], ['m', 'M112.2', 'Máy cắt uốn', 'ca', 0.32]]]]],
['THÂN', [['AE.22220', 'Xây tường gạch, vữa XM mác 75', 'm3', 40, [['vl', 'V3', 'Gạch rỗng', 'viên', 550], ['nc', 'N3', 'Nhân công nhóm 3', 'công', 1.9]]], ['AK.21120', 'Trát tường ngoài', 'm2', 900, [['nc', 'N3', 'Nhân công nhóm 3', 'công', 0.26], ['m', 'M112.3', 'Máy trộn vữa', 'ca', 0.003]]]]]];
const G = { vl: 'Vật liệu', nc: 'Nhân công', m: 'Máy thi công' }, r6 = (x) => Math.round(x * 1e6) / 1e6;
function estimator() {
  const { w } = browser(['js/excel-import.js', 'js/excel-detect.js'], (x) => Object.assign(x, { DOMParser: x.DOMParser }));
  const book = (sheets) => { const list = Object.entries(sheets).map(([name, rows]) => ({ name, rows: rows.map((r) => r.map((v) => (v == null ? undefined : { v, f: null }))), nrows: rows.length, ncols: Math.max(...rows.map((r) => r.length)) })); return { names: list.map((x) => x.name), load: async (i) => list[i] }; };
  return async (sheets) => { const e = await w.DtioExcel.readEstimate(book(sheets)); if (!e) return null; const ws = e.parts.flatMap((p) => p.works), sum = (k) => r6(ws.flatMap((x) => x.res).filter((x) => x.kind === k).reduce((a, x) => a + x.qty, 0)); return { e, hm: e.parts.map((p) => p.name).join('|'), ct: ws.map((x) => x.code).join(), out: [sum('vl'), sum('nc'), sum('m')].join(' ') }; };
}
const TRUE = (() => { const s = { vl: 0, nc: 0, m: 0 }; WORKS.forEach(([, ws]) => ws.forEach(([, , , q, rs]) => rs.forEach(([k, , , , d]) => { s[k] += q * d; }))); return [s.vl, s.nc, s.m].map(r6).join(' '); })();
const each = (head, work, res, group = (k) => [null, null, G[k]]) => { const out = [['BẢNG PHÂN TÍCH VẬT TƯ'], ['CÔNG TRÌNH: Nhà A'], [], ...head]; let n = 0; WORKS.forEach(([hm, ws]) => { out.push(['HẠNG MỤC: ' + hm]); ws.forEach((x) => { out.push(work(++n, x)); let last = ''; x[4].forEach((r) => { if (group && r[0] !== last) out.push(group(r[0])); last = r[0]; out.push(res(r, x[3])); }); }); }); return out; };

test('nhận diện dự toán: nhiều khuôn bảng khác nhau cho cùng một kết quả', async () => {
  const read = estimator(), CT = WORKS.flatMap(([, ws]) => ws.map((x) => x[0])).join();
  const cases = {
    'hai cột mã, có tổng hao phí': { PTVT: each([['STT', 'Mã hiệu ĐG', 'Mã VT', 'Tên công tác / vật tư', 'ĐVT', 'Khối lượng', 'Định mức', 'KL hao phí']], (n, x) => [n, x[0], null, x[1], x[2], x[3]], (r, q) => [null, null, r[1], r[2], r[3], null, r[4], r[4] * q], (k) => [null, null, null, G[k]]) },
    'định mức chia 3 cột VL, NC, máy': { 'Hao phí': each([['STT', 'Mã hiệu', 'Tên công tác', 'Đơn vị', 'Khối lượng', 'Mức hao phí', null, null, 'Khối lượng hao phí'], [null, null, null, null, null, 'Vật liệu', 'Nhân công', 'Máy', 'Vật liệu', 'Nhân công', 'Máy']], (n, x) => [n, ...x.slice(0, 4)], (r, q) => { const a = [null, null, r[2], r[3], null, null, null, null, null, null, null], i = ['vl', 'nc', 'm'].indexOf(r[0]); a[5 + i] = r[4]; a[8 + i] = r[4] * q; return a; }, null) },
    'đơn giá chi tiết + tiên lượng': {
      'Đơn giá XD': each([['TT', 'Mã số', 'Thành phần hao phí', 'Đơn vị', 'Định mức', 'Đơn giá', 'Hệ số', 'Thành tiền']], (n, x) => [n, x[0], x[1], x[2], 1], (r) => [null, r[1], r[2], r[3], r[4] * 2, 1000, 0.5, 1]),
      'Dự toán XD': [['STT', 'Mã hiệu', 'Nội dung công việc', 'Đơn vị tính', 'Khối lượng', 'Đơn giá'], ...WORKS.flatMap(([hm, ws]) => [['HẠNG MỤC: ' + hm], ...ws.map((x, i) => [i + 1, ...x.slice(0, 4), 5000])])] },
    'không có dòng tiêu đề': { Sheet1: each([], (n, x) => [n, ...x.slice(0, 4)], (r, q) => [null, r[1], r[2], r[3], null, r[4], r[4] * q]) },
    'cột số không ghi tên, hao phí có đánh số': { Data: each([['Mã', 'STT', 'Tên', 'Đơn vị', 'Khối lượng', 'Cột A', 'Cột B']], (n, x) => [x[0], null, x[1], x[2], x[3]], (r, q) => [r[1], 1, r[2], r[3], null, r[4], r[4] * q], (k) => [null, null, G[k]]) },
    'từng khối phân tích đơn giá + bảng khối lượng': {
      'Phân tích': WORKS.flatMap(([, ws]) => ws.flatMap((x) => [[`Công tác: ${x[0]} - ${x[1]}`], ['Đơn vị tính: ' + x[2]], ['STT', 'Thành phần hao phí', 'Đơn vị', 'Khối lượng', 'Đơn giá', 'Thành tiền'], ...x[4].flatMap((r, i) => [['I', G[r[0]]], [i + 1, r[2], r[3], r[4], 10, 10 * r[4]]]), [null, 'Chi phí chung', 'đ', null, null, 99], []])),
      'Khối lượng': [['STT', 'Mã hiệu', 'Tên công việc', 'Đơn vị', 'Khối lượng'], ...WORKS.flatMap(([hm, ws]) => [['HẠNG MỤC: ' + hm], ...ws.map((x, i) => [i + 1, ...x.slice(0, 4)])])] },
  };
  for (const [name, sheets] of Object.entries(cases)) { const x = await read(sheets); assert.ok(x, name); assert.deepEqual([name, x.hm, x.ct, x.out], [name, 'MÓNG|THÂN', CT, TRUE]); }
});

test('nhận diện dự toán: chữ VNI, TCVN3; đối chiếu bảng tổng hợp vật tư; file lạ thì trả về trống', async () => {
  const read = estimator();
  const vni = { PTVT: [['STT', 'Maõ hieäu', 'Teân coâng taùc', 'Ñôn vò', 'Khoái löôïng', 'Ñònh möùc', 'Khoái löôïng hao phí'], ['HAÏNG MUÏC: MOÙNG'], [1, 'AF.11110', 'Ñoå beâ toâng loùt', 'm3', 10], [null, null, 'Nhaân coâng'], [null, 'N2', 'Nhaân coâng nhoùm 2', 'coâng', null, 1.5, 15], [null, null, 'Maùy thi coâng'], [null, 'M1', 'Maùy troän', 'ca', null, 0.1, 1], [null, null, 'Vaät lieäu'], [null, 'V1', 'Xi maêng', 'kg', null, 200, 2000]] };
  const a = await read(vni);
  assert.equal(a.hm + ' / ' + a.e.parts[0].works[0].name, 'MÓNG / Đổ bê tông lót'); assert.equal(a.out, '2000 15 1');
  const tong = { ...vni, THVT: [['STT', 'Mã số', 'Tên vật tư', 'Đơn vị', 'Khối lượng'], ['I', null, 'VẬT LIỆU'], [1, 'V1', 'Xi măng', 'kg', 2000], ['II', null, 'NHÂN CÔNG'], [1, 'N2', 'Nhân công nhóm 2', 'công', 15], ['III', null, 'MÁY'], [1, 'M1', 'Máy trộn', 'ca', 9]] };
  const b = await read(tong);
  assert.deepEqual([b.e.sum.ok, b.e.sum.all, b.e.sum.bad[0].name], [2, 3, 'Máy trộn']);
  assert.equal(await read({ A: [['Họ tên', 'Điện thoại'], ['An', '090'], ['Bình', '091'], ['Chi', '092'], ['Dũng', '093']] }), null);
});

test('khối lượng công tác đổi thì hao phí, số ngày đổi theo; kiểm tra trước khi xuất chỉ ra chỗ thiếu', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), Q = w.QLSheets, plan = { '': { bd: '2026-03-01', kt: '2026-06-30', nguoi: '10' } };
  const est = { parts: [{ name: 'M', works: [{ code: 'AF.1', name: 'Đổ bê tông móng mác 250', unit: 'm3', qty: 100, res: [{ kind: 'nc', code: 'N2', name: 'Nhân công', unit: 'công', per: 0.5, qty: 50 }, { kind: 'vl', code: 'V', name: 'Xi măng PCB40', unit: 'kg', per: 300, qty: 30000 }] }] }] };
  const rows = Q.estimateRows(est), mats = [], run = () => { Q.renumber(rows); Q.autoFill(rows, plan); Q.syncMaterials(rows, mats, plan); };
  run(); const work = rows[1], labor = rows.find((r) => r.loai === 'nc');
  assert.deepEqual([labor.dm, labor.kl, work.so_ngay_tc], ['0,5', '50', '5']);
  work.kl = '300'; run();
  assert.deepEqual([labor.kl, work.so_ngay_tc, mats[0].kl, mats[0].tieu_chuan, mats[0].so_mau], ['150', '15', '90000', 'TCVN 6260:2020', '2']);
  labor.kl = '40'; run(); assert.equal(labor.kl, '40');      // gõ tay thì giữ
  const text = Q.audit({ du_an: 'Dự án mới', tien_do_tc: plan }, rows, mats, { du_an: 'Dự án mới' }).map((x) => x.text).join('\n');
  assert.match(text, /chữ mẫu: tên dự án/); assert.match(text, /1 vật liệu đầu vào chưa ghi nguồn gốc/);
  work.ngay_cv = '2026-03-02'; run();
  assert.match(Q.audit({}, rows, mats).map((x) => x.text).join('\n'), /1 công tác nghiệm thu trước khi thi công xong/);
});

// ---------- tiến độ theo trình tự thi công ----------
test('tiến độ: đọc tên công tác để xếp trước sau, không có ngày trống, nghiệm thu trong tiến độ', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), Q = w.QLSheets;
  const names = ['Đào móng công trình, chiều rộng móng <= 6m, bằng máy đào 0,8m3', 'Lắp dựng khuôn cửa đơn', 'Đổ bê tông thủ công bằng máy trộn, bê tông lót móng, đá 4x6, mác 100', 'Ván khuôn gỗ. Ván khuôn móng cột, móng tròn', 'Lắp đặt quạt trần', 'Lắp đặt đèn ống dài 1,2m, hộp đèn 4 bóng', 'Lắp đặt dây đơn ≤ 2,5mm2',
    'Công tác gia công lắp dựng cốt thép. Cốt thép móng, đường kính cốt thép <= 18mm', 'Công tác gia công lắp dựng cốt thép. Cốt thép cột, trụ, đường kính cốt thép <= 10mm', 'Lắp đặt vòi rửa vệ sinh', 'Ván khuôn gỗ. Ván khuôn xà dầm, giằng', 'Cốt thép xà dầm, giằng, đường kính cốt thép <= 10mm', 'Bê tông móng, đá 1x2, mác 250', 'Bê tông cột, đá 1x2, mác 250', 'Ván khuôn cột vuông', 'Bê tông xà dầm, giằng, sàn mái, mác 250',
    'Đắp đất móng, độ chặt K=0,9', 'Xây tường thẳng, vữa XM mác 75', 'Trát tường ngoài, vữa XM mác 75', 'Lát nền gạch 600x600', 'Bả bằng bột bả vào tường', 'Sơn tường ngoài nhà đã bả', 'Lắp cửa vào khuôn', 'Vận chuyển đất bằng ô tô'];
  const est = { parts: [{ name: '1', works: names.map((name, i) => ({ code: 'TT', name, unit: 'm2', qty: 10, res: [{ kind: 'nc', code: 'N', name: '- Nhân công bậc 3,0/7 - Nhóm 1', unit: 'công', qty: 5 + ((i * 7) % 40) }, { kind: 'm', code: 'M', name: '- Máy đào một gầu, bánh xích - dung tích gầu: 0,80 m3', unit: 'ca', qty: 2 }] })) }] };
  for (const [kt, nguoi] of [['2027-06-30', '10'], ['2027-01-31', '4'], ['2027-01-10', '10']]) {
    const plan = { '': { bd: '2026-12-26', kt, nguoi, xep: '1' } }, rows = Q.estimateRows(est), run = () => { Q.renumber(rows); Q.autoFill(rows, plan); };
    run(); const at = (t) => rows.find((r) => r.loai === 'ct' && r.ten.includes(t)), works = rows.filter((r) => r.loai === 'ct');
    const order = ['Đào móng', 'bê tông lót', 'Cốt thép móng', 'Ván khuôn móng', 'Bê tông móng', 'Đắp đất', 'Cốt thép cột', 'Ván khuôn cột', 'Bê tông cột', 'Ván khuôn xà dầm', 'Cốt thép xà dầm', 'Bê tông xà dầm', 'Xây tường', 'khuôn cửa đơn', 'Trát tường', 'Lát nền', 'Bả bằng', 'Sơn tường', 'cửa vào khuôn', 'dây đơn', 'quạt trần', 'vòi rửa'].map(at);
    for (let i = 1; i < order.length; i++) assert.ok(order[i - 1].ngay_lm <= order[i].ngay_lm && order[i - 1].ngay_kt <= order[i].ngay_kt, `${kt}: ${order[i - 1].ten} trước ${order[i].ten}`);
    if (kt !== '2027-01-10') for (let i = 1; i < order.length; i++) assert.ok(order[i - 1].ngay_kt < order[i].ngay_lm, `${kt}: ${order[i].ten} chờ ${order[i - 1].ten} xong`);
    assert.equal(at('Vận chuyển đất').ngay_lm >= at('Đào móng').ngay_lm, true);
    assert.deepEqual([...Q.idleDays(rows, plan)], []);
    assert.ok(works.every((r) => r.ngay_kt <= kt && r.ngay_cv >= r.ngay_kt));
    const before = JSON.stringify(rows); run(); assert.equal(JSON.stringify(rows), before);
    const { items } = Q.diaryDocs(rows, [], { data: { tien_do_tc: plan } }, null, []), first = items[0].doc.data.f;
    assert.ok(items.every((x) => x.doc.data.f.cong_viec && /^Nhân công: \d+ người$/.test(x.doc.data.f.nhan_cong)));
    assert.match(first.may_thi_cong, /^Máy đào một gầu, bánh xích: \d+ máy$/);
    // kéo một thanh làm hở ngày: công tác liền trước tự kéo dài ra
    const wall = at('Xây tường'); wall.ngay_lm = wall.ngay_kt; delete wall._d; run();
    assert.deepEqual([...Q.idleDays(rows, plan)], []);
  }
});

test('biên bản có sẵn: đúng địa điểm, không còn dòng nhắc ký, có tên người ký', () => {
  const { w } = browser(['js/render.js']), R = w.Render;
  const src = readFileSync(new URL('../../static/js/render.js', import.meta.url), 'utf8');
  assert.ok(!/Ký, ghi rõ họ tên/.test(src));
  const proj = { du_an: 'Tên công trình', dia_diem: 'Đà Nẵng', nhan_su: [{ party: 'nttc', ho_ten: 'Kỹ Thuật', chuc_vu: 'Cán bộ kỹ thuật' }, { party: 'nttc', ho_ten: 'Chỉ Huy', chuc_vu: 'Chỉ huy trưởng' }, { party: 'tvgs', ho_ten: 'Giám Sát', ky: true }] };
  const tpl = { code: 'X', name: 'Biên bản', fields: ['dia_diem'], parties: [], signers: ['tvgs', 'nttc', 'tn'] };
  const data = R.defaultData(tpl, proj); assert.equal(data.f.dia_diem, 'Đà Nẵng');
  const html = R.renderDoc(tpl, { data }, proj, {});
  assert.match(html, /<b>Giám Sát<\/b>/); assert.match(html, /<b>Chỉ Huy<\/b>/); assert.equal((html.match(/Đà Nẵng/g) || []).length, 1);
});

// ---------- cọc khoan nhồi ----------
test('cọc khoan nhồi: tự tính, bắt lỗi, dựng đủ biên bản từng cọc', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), P = w.QLPile, R = w.Render, Q = w.QLSheets;
  const cat = JSON.parse(readFileSync(new URL('../../static/data/bieu-mau-nghiem-thu.json', import.meta.url), 'utf8'));
  assert.equal(Q.parseValue('dt', '26/12/2026 8:30'), '2026-12-26T08:30'); assert.equal(Q.parseValue('dt', '8h30 26/12/2026'), '2026-12-26T08:30');
  assert.equal(Q.parseValue('dt', '26/12/2026'), '2026-12-26'); assert.equal(Q.parseValue('dt', '46382.354166667'), '2026-12-26T08:30'); assert.equal(Q.parseValue('dt', '2026-12-26 08:30:00'), '2026-12-26T08:30');
  assert.deepEqual([P.fits('10', '≤ 10'), P.fits('6', '< 6'), P.fits('1,1', '1,05–1,15'), P.fits('46', '18-45'), P.fits('', '≤ 1'), P.fits('5', 'theo thiết kế')], [true, false, true, false, null, null]);
  assert.deepEqual([...P.series('C09', 3, [{ so_hieu_coc: 'C10' }])], ['C09', 'C11']);
  const Y = { duong_kinh_tk: '800', cao_do_mat_bang: '-1', cao_do_cat_dau_coc: '-3', cao_do_mui_coc_tk: '-34', bt_mac: 'B30' };
  const rows = P.series('C1', 2, []).map((so_hieu_coc) => ({ so_hieu_coc })), c1 = rows[0];
  Object.assign(c1, { khoan_bd: '2026-12-20T07:00', khoan_kt: '2026-12-20T15:00', chieu_sau_tt: '33,2', can_lang: '4', dd_ty_trong: '1,1', bt_bd: '2026-12-21T01:00', bt_kt: '2026-12-21T04:00', bt_xe: '01:05/001/19/7; 01:40/002/19/10,5', bt_do_sut: '19', ket_luan_coc: 'Đạt' });
  const proj = { data: { du_an: 'Dự án', coc_yc: Y, nhan_su: [{ party: 'nttc', ho_ten: 'Chỉ Huy', chuc_vu: 'Chỉ huy trưởng' }, { party: 'nttc', ho_ten: 'Kỹ Thuật', chuc_vu: 'Cán bộ kỹ thuật' }, { party: 'tvgs', ho_ten: 'Giám Sát', chuc_vu: 'TVGS' }] } }, all = P.common(proj.data);
  P.fill(rows, all);
  assert.deepEqual([c1.chieu_sau_tk, c1.chieu_dai_coc, c1.cao_do_mui_coc_tt, c1.bt_ly_thuyet, c1.bt_thuc_te, c1.bt_he_so, c1.bt_so_to], ['33', '31', '-34,2', '15,68', '17,5', '1,12', '3']);
  assert.deepEqual([1, 2, 3, 4, 5, 6].map((i) => c1['nt_0' + i]), ['2026-12-20T15:00', '2026-12-20T17:00', '2026-12-20T19:00', '2026-12-20T21:00', '2026-12-20T23:00', '2026-12-21T04:00']);
  assert.equal(c1.nen_ngay, '2027-01-18'); assert.equal(c1.nt_07, '2027-01-18T08:00'); assert.deepEqual([...P.faults(c1, all)], []);
  const before = JSON.stringify(rows); P.fill(rows, all); assert.equal(JSON.stringify(rows), before);
  const codes = P.FORMS.map((x) => x[0]), html = (x) => R.renderDoc(x.tpl, x.doc, proj, cat);
  let items = P.docs(codes, rows, [], proj, cat.templates, R, {});
  assert.equal(items.filter((x) => x.doc.number.startsWith('C1')).length, 9); assert.ok(!items.some((x) => x.doc.number.startsWith('C2')));   // C2 chưa thi công
  assert.equal(P.docs(codes, rows, [], proj, cat.templates, R, { blank: true, byPile: true }).filter((x) => x.file === 'coc-C2').length, 9);
  const nt1 = html(items.find((x) => x.tpl.code === 'NT-CKN-01')), nk = html(items.find((x) => x.tpl.code === 'NK-CKN-01'));
  assert.match(nt1, /15 giờ 00, ngày 20 tháng 12 năm 2026/); assert.match(nt1, /Sâu 33,2 m, cao độ đáy -34,2<\/td><td>Đạt/); assert.match(nt1, /☒ Chấp nhận nghiệm thu/);
  assert.match(nk, /<b>Chỉ Huy<\/b>[\s\S]*<b>Kỹ Thuật<\/b>[\s\S]*<b>Giám Sát<\/b>/); assert.match(nk, /<td>002<\/td><td>190<\/td><td>10,5<\/td>/);
  // số liệu không đạt: báo lỗi, không tự tick "Chấp nhận"
  c1.can_lang = '15'; c1.bt_kt = '2026-12-20T23:00'; P.fill(rows, all);
  assert.deepEqual([...P.faults(c1, all)].map((x) => x[0]).slice(0, 2), ['can_lang', 'bt_kt']); assert.match(P.audit(rows, all).map((x) => x.text).join(), /1 cọc có số liệu không đạt/);
  items = P.docs(['NT-CKN-03'], rows, [], proj, cat.templates, R, {}); assert.match(html(items[0]), /15 cm<\/td><td>Không đạt/); assert.match(html(items[0]), /☐ Chấp nhận nghiệm thu/);
  c1.so_hieu_coc = ''; P.fill(rows, all); assert.ok(!c1.duong_kinh_tk && !c1._a && c1.khoan_kt);
});

// ---------- đợt nghiệm thu, chốt số ngày, nội dung biên bản ----------
test('tách đợt nghiệm thu theo tầng, chốt số và ngày, biên bản không tự chấp thuận', () => {
  const { w } = browser(['js/render.js', 'js/coc-nhoi.js', 'js/sheets.js']), Q = w.QLSheets, R = w.Render;
  const cat = JSON.parse(readFileSync(new URL('../../static/data/bieu-mau-nghiem-thu.json', import.meta.url), 'utf8')), tpl = (c) => cat.templates.find((t) => t.code === c);
  const work = (ten, cong) => [{ ma: 'AF.1', ten, dv: 'm3', kl: '70', loai: 'ct' }, { ma: 'N1', ten: 'Nhân công', dv: 'công', dm: String(cong / 70), loai: 'nc' }];
  const rows = [{ ma: 'HM', ten: 'Phần thân' }, ...work('Đổ bê tông cột, chiều cao <= 28m, mác 300', 140), { ten: 'Bê tông M300', dv: 'm3', kl: '70', loai: 'vl' }, ...work('Cốt thép cột, chiều cao <= 28m', 210), ...work('Ván khuôn cột, chiều cao <= 28m', 210), ...work('Trát tường trong, vữa xi măng', 350)];
  const plan = { '': { bd: '2027-03-01', kt: '2027-09-30', nguoi: '5', xep: '1', dot: '1', tang: '5' } }, dv = [], calc = () => { Q.renumber(rows); Q.autoFill(rows, plan); Q.syncMaterials(rows, dv, plan); };
  calc();
  const works = rows.filter((r) => r.loai === 'ct'), dots = (x) => rows.slice(rows.indexOf(x) + 1).filter((r, i, a) => r.loai === 'dot' && a.slice(0, i).every((y) => y.loai === 'dot'));
  assert.deepEqual([...works].map((x) => x.so_dot), ['5', '5', '5', '5']); assert.equal(dots(works[1])[2].ten, 'Tầng 3'); assert.equal(dots(works[1])[2].stt, '2-3');
  dots(works[0]).forEach((pour, i) => [1, 2].forEach((k) => assert.ok(dots(works[k])[i].ngay_cv <= pour.ngay_lm, `tầng ${i + 1}: nghiệm thu trước khi đổ`)));
  assert.equal(Q.castLate(rows).length, 0); assert.equal(Q.idleDays(rows, plan).length, 0);
  const once = JSON.stringify(rows); calc(); assert.equal(JSON.stringify(rows), once);
  // biên bản, phiếu yêu cầu, lấy mẫu theo từng đợt
  const proj = { data: { du_an: 'DA', nhan_su: [], tien_do_tc: plan } }, docs = (c, pick = []) => Q.workDocs(tpl(c), rows, pick, proj), html = (x) => R.renderDoc(x.tpl, x.doc, proj, cat);
  assert.equal(docs('BBNT-CV').length, 20); assert.equal(docs('BBNT-CV', [dots(works[1])[2]]).length, 1); assert.deepEqual([...Q.siteDocs(tpl('BBLM-BT'), rows, [], proj)].map((x) => x.doc.number), ['1.1-1', '1.1-2', '1.1-3', '1.1-4', '1.1-5']);
  const pyc = docs('PYC')[0], f = pyc.doc.data.f, gap = (Date.parse(f.tg_bat_dau) - Date.parse(f.tg_gui_phieu)) / 36e5;
  assert.ok(gap > 0 && gap <= 24); assert.match(html(pyc), /Thời gian gửi phiếu/); assert.ok(!/<b>Bắt đầu:/.test(html(pyc)));
  let bb = html(docs('BBNT-CV')[5]); assert.match(bb, /☐ Chấp thuận nghiệm thu/); assert.match(bb, /Khối lượng nghiệm thu:<\/b> 14 m3/); assert.match(bb, /TCVN 4453:1995/);
  dots(works[1])[0].ket_luan = 'Đạt'; dots(works[1])[1].ket_luan = 'Không đạt'; bb = html(docs('BBNT-CV')[5]); assert.match(bb, /☒ Chấp thuận nghiệm thu/); assert.match(html(docs('BBNT-CV')[6]), /☐ Chấp thuận[\s\S]*☒ Không chấp thuận/);
  // chốt công tác 2: chèn công tác, sửa ngày hoàn thành không làm đổi
  const lock = [works[1], ...dots(works[1])]; lock.forEach((r) => { r.chot = '2027-09-30'; if (r.loai !== 'dot') r._so = r.stt; }); const old = JSON.stringify(docs('BBNT-CV', [works[1]]).map((x) => x.doc));
  rows.splice(1, 0, ...work('Đào móng', 50)); plan[''].kt = '2027-12-31'; plan[''].tang = '7'; calc();
  assert.equal(JSON.stringify(docs('BBNT-CV', [works[1]]).map((x) => x.doc)), old); assert.equal(works[1].stt, '2'); assert.equal(new Set(docs('BBNT-CV').map((x) => x.doc.number)).size, docs('BBNT-CV').length); assert.equal(works[0].so_dot, '7');
  // gõ 1: không tách; tắt gợi ý: dữ liệu như bản cũ
  works[3].so_dot = '1'; calc(); assert.equal(dots(works[3]).length, 0);
});
