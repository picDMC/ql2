// Đăng nhập bằng Supabase Auth (supabase-js). Quyền thật do máy chủ API quyết định (app/core/auth.py); file này chỉ lo phiên đăng nhập.
(function () {
  const URL_ = (window.QLCL_SUPABASE_URL || '').trim().replace(/\/(rest|auth)\/v1.*$/, '').replace(/\/+$/, '');
  const KEY = (window.QLCL_SUPABASE_KEY || '').trim();
  const listeners = [];
  let sb = null, session = null;
  const configured = !!(URL_ && KEY && window.supabase);
  if (configured) {
    sb = window.supabase.createClient(URL_, KEY, { auth: { persistSession: true, autoRefreshToken: true } });
    sb.auth.onAuthStateChange((ev, s) => { session = s; listeners.forEach((f) => { try { f(ev, s); } catch (e) { console.warn(e); } }); });
  }
  const ready = configured ? sb.auth.getSession().then(({ data }) => { session = data.session; }).catch(() => {}) : Promise.resolve();
  const need = () => { if (!configured) throw new Error('Chưa cấu hình Supabase (SUPABASE_URL / SUPABASE_ANON_KEY của dịch vụ giao diện trên Render).'); };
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
