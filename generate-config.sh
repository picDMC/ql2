#!/bin/sh
# Sinh static/config.js từ static/config.template.js lúc build trên Render.
# API_BASE_URL, SUPABASE_URL, SUPABASE_ANON_KEY đặt trong Render → Environment Variables, không hardcode trong git.
set -e

if [ -z "$API_BASE_URL" ]; then
  echo "Thieu bien API_BASE_URL - set trong Render Environment Variables"
  exit 1
fi

sed -e "s|__API_BASE_URL__|${API_BASE_URL}|g" -e "s|__SUPABASE_URL__|${SUPABASE_URL}|g" -e "s|__SUPABASE_ANON_KEY__|${SUPABASE_ANON_KEY}|g" static/config.template.js > static/config.js
echo "Da sinh static/config.js voi API_BASE_URL=${API_BASE_URL}"
