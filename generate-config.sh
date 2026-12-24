#!/bin/sh
# Sinh static/config.js từ static/config.template.js lúc build trên Render.
# API_BASE_URL, SUPABASE_URL, SUPABASE_ANON_KEY đặt trong Render → Environment Variables, không hardcode trong git.
set -e

if [ -z "$API_BASE_URL" ]; then
  echo "Thieu bien API_BASE_URL - set trong Render Environment Variables"
  exit 1
fi

# Thiếu khóa Supabase thì web chạy được ở chế độ dùng thử nhưng KHÔNG đăng nhập/đăng ký được: dừng build để lỗi lộ ngay trong Render Logs.
if [ -z "$ALLOW_NO_SUPABASE" ]; then
  if [ -z "$SUPABASE_URL" ] || [ -z "$SUPABASE_ANON_KEY" ]; then
    echo "Thieu SUPABASE_URL hoac SUPABASE_ANON_KEY - them vao Render > Static Site > Environment roi deploy lai"
    exit 1
  fi
fi

sed -e "s|__API_BASE_URL__|${API_BASE_URL}|g" -e "s|__SUPABASE_URL__|${SUPABASE_URL}|g" -e "s|__SUPABASE_ANON_KEY__|${SUPABASE_ANON_KEY}|g" static/config.template.js > static/config.js
echo "Da sinh static/config.js voi API_BASE_URL=${API_BASE_URL}"

# Nén JS/CSS để web tải nhanh. Chỉ chạy trên Render (không đụng mã nguồn ở máy bạn); lỗi thì giữ nguyên file gốc.
if [ -n "$RENDER" ]; then
  for f in static/js/*.js static/css/*.css; do
    if npx -y esbuild@0.25.0 "$f" --minify --charset=utf8 --log-level=warning --outfile=/tmp/min.out; then cp /tmp/min.out "$f"; else echo "Bo qua nen: $f"; fi
  done
  # Đóng dấu phiên bản: mỗi lần deploy, máy người dùng tự tải bản mới
  sed -i "s|__BUILD__|$(date +%s)|" static/sw.js
fi
