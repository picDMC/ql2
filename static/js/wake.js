// Giữ máy chủ API (Render free ngủ sau ~15 phút) luôn thức khi còn mở web: gọi ngay, rồi 14 phút/lần.
(() => {
  const base = String(window.QLCL_API_BASE || '').replace(/\/+$/, '');
  if (!/^https?:/.test(base)) return;
  const EVERY = 14 * 60 * 1000;
  let last = 0;
  const ping = () => { last = Date.now(); fetch(base + '/api/ping', { mode: 'no-cors', cache: 'no-store', credentials: 'omit' }).catch(() => {}); };
  ping();
  setInterval(ping, EVERY);
  document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - last > EVERY) ping(); });
})();
