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
  const order = ['js/auth.js', 'js/local.js', 'js/word.js', 'js/render.js', 'js/word-template.js', 'js/word-ui.js', 'js/sheets.js', 'js/app.js'];
  const { w, errors } = browser(order);
  for (let i = 0; i < 100 && !w.document.querySelector('.xl-page'); i++) await new Promise((ok) => setTimeout(ok, 50));
  assert.ok(w.document.querySelector('.xl-page'), w.document.getElementById('app').textContent.slice(0, 200));
  assert.deepEqual(errors, []);
  w.close();
});

test('hai người cùng sửa: gộp khi khác dòng, trùng dòng hoặc cùng chèn/xóa thì phải hỏi', () => {
  const { w } = browser(['js/render.js', 'js/sheets.js']);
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
  const { w } = browser(['js/render.js', 'js/sheets.js']), Q = w.QLSheets;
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
  assert.match(day(steel.ngay_lm).nhan_cong, /Nhân công nhóm 2: 20 người/);
  assert.match(day(pour.ngay_lm).may_thi_cong, /Máy bơm bê tông 50 m3\/h: 1 máy/);
  assert.match(day(pour.ngay_lm).nghiem_thu, /Lấy mẫu hiện trường: Bê tông M350.*2 tổ mẫu/);
  assert.match(day(pour.ngay_cv).nghiem_thu, /Đổ bê tông/);
});

test('dự án cũ (không đặt số người mỗi tổ): giữ cách chia ngày như trước', () => {
  const { w } = browser(['js/render.js', 'js/sheets.js']), Q = w.QLSheets;
  const rows = [{ ma: 'AF.1', ten: 'Đổ bê tông móng', dv: 'm3', kl: '10' }, { ten: 'Bê tông M250', dv: 'm3', kl: '10', loai: 'vl' }];
  Q.renumber(rows); Q.autoFill(rows, { '': { bd: '2026-01-01', kt: '2026-03-31' } });
  assert.equal(rows[0].so_ngay_tc, undefined);
  assert.equal(rows[1].ngay_lm, '2026-01-01');
});
