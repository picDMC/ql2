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
