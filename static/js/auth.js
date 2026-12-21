// Đăng nhập bằng Supabase Auth (supabase-js). Quyền thật do máy chủ API quyết định (app/core/auth.py); file này chỉ lo phiên đăng nhập.
(function () {
  const clean = (v) => String(v || '').trim().replace(/^["']|["']$/g, '').trim();
  const URL_ = clean(window.QLCL_SUPABASE_URL).replace(/\/(rest|auth)\/v1.*$/, '').replace(/\/+$/, '');
  const KEY = clean(window.QLCL_SUPABASE_KEY);
  const PLACEHOLDER = /^__.*__$/;   // config.js chưa được sinh (còn nguyên chỗ trống của file mẫu)
  const listeners = [];
  let sb = null, session = null;
  // Nêu đúng nguyên nhân thay vì một câu chung chung
  function problem() {
    if (!window.supabase) return 'Không nạp được thư viện đăng nhập (js/vendor/supabase.js). Tải lại trang bằng Ctrl+F5; nếu vẫn lỗi, kiểm tra bản build trên Render có thư mục static/js/vendor.';
    if (!URL_ || PLACEHOLDER.test(URL_)) return 'Dịch vụ giao diện trên Render thiếu biến SUPABASE_URL (hoặc chưa build lại sau khi thêm). Mở /config.js của trang để kiểm tra.';
    if (!KEY || PLACEHOLDER.test(KEY)) return 'Dịch vụ giao diện trên Render thiếu biến SUPABASE_ANON_KEY (hoặc chưa build lại sau khi thêm). Mở /config.js của trang để kiểm tra.';
    if (!/^https:\/\/[a-z0-9-]+\.supabase\.co$/i.test(URL_) && !/^http:\/\/localhost/.test(URL_)) return 'SUPABASE_URL không đúng dạng https://<mã-project>.supabase.co (hiện là: ' + URL_ + ').';
    return '';
  }
  const configured = !problem();
  if (configured) {
    sb = window.supabase.createClient(URL_, KEY, { auth: { persistSession: true, autoRefreshToken: true } });
    sb.auth.onAuthStateChange((ev, s) => { session = s; listeners.forEach((f) => { try { f(ev, s); } catch (e) { console.warn(e); } }); });
  }
  const ready = configured ? sb.auth.getSession().then(({ data }) => { session = data.session; }).catch(() => {}) : Promise.resolve();
  const need = () => { if (!configured) throw new Error(problem()); };
  const msg = (e) => (/Invalid login/i.test(e.message) ? 'Email hoặc mật khẩu không đúng (hoặc chưa xác nhận email).' : e.message);
  const ok = (r) => { if (r.error) throw new Error(msg(r.error)); return r.data; };

  window.QLAuth = {
    configured, ready,
    onChange: (f) => listeners.push(f),
    session: () => session,
    email: () => (session && session.user && session.user.email) || '',
    // Token luôn mới: tab nền/máy ngủ có thể làm bộ hẹn giờ tự làm mới bị đóng băng; getSession() tự làm mới khi sắp hết hạn.
    async token() {
      if (!configured) return '';
      try { const { data } = await sb.auth.getSession(); if (data && data.session) session = data.session; } catch (e) { /* dùng token cũ */ }
      return (session && session.access_token) || '';
    },
    async refresh() {
      if (!configured) return '';
      try { const { data, error } = await sb.auth.refreshSession(); if (!error && data && data.session) { session = data.session; return session.access_token; } } catch (e) { /* hết phiên */ }
      return '';
    },
    async signIn(email, password) { need(); return ok(await sb.auth.signInWithPassword({ email, password })); },
    async signUp(name, email, password) {
      need();
      const d = ok(await sb.auth.signUp({ email, password, options: { data: { name }, emailRedirectTo: location.origin } }));
      return { needConfirm: !d.session };
    },
    async signOut() { if (configured) { try { await sb.auth.signOut(); } catch (e) { /* bỏ qua */ } } session = null; },
    async resetPassword(email) { need(); ok(await sb.auth.resetPasswordForEmail(email, { redirectTo: location.origin })); },
    async setPassword(password) { need(); ok(await sb.auth.updateUser({ password })); },
  };
})();
