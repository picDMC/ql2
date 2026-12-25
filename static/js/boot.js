// Chạy trước mọi script khác. Để thành file riêng (không viết thẳng trong index.html) vì Content-Security-Policy chỉ cho script cùng tên miền.
// Không để trang trắng: báo lỗi nạp/chạy script, hoặc nhắc khi máy chủ phản hồi chậm.
(function () {
  function say(t) { var b = document.getElementById('boot'); if (b) { b.textContent = t + ' '; var a = document.createElement('a'); a.href = ''; a.textContent = 'Tải lại'; b.appendChild(a); } }
  addEventListener('error', function (e) { say('Lỗi tải trang: ' + (e.message || (e.target && e.target.src) || 'không rõ') + '.'); }, true);
  setTimeout(function () { say('Bạn vui lòng chờ trong giây lát hoặc nhấn nút'); }, 8000);
})();
// Lưu giao diện trên máy: từ lần mở thứ 2 không phải tải lại qua mạng (xem sw.js)
// Đợi trang tải xong mới cài, để không giành đường truyền với giao diện ở lần mở đầu
if ('serviceWorker' in navigator) addEventListener('load', function () { navigator.serviceWorker.register('/sw.js').catch(function () {}); });
