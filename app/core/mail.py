"""Gửi thư lời mời qua HTTP API của Resend (tùy chọn). Không đặt RESEND_API_KEY thì bỏ qua: người mời tự gửi liên kết.

Dùng HTTP thay vì SMTP vì gói Render miễn phí có thể chặn cổng SMTP.
"""
import json
import logging
import os
import urllib.request

log = logging.getLogger('mail')


def app_url():
    return os.getenv('APP_URL', 'https://hscl.io.vn').strip().rstrip('/')


def configured():
    return bool(os.getenv('RESEND_API_KEY', '').strip() and os.getenv('MAIL_FROM', '').strip())


def send(to, subject, text):
    if not configured():
        return
    body = json.dumps({'from': os.environ['MAIL_FROM'].strip(), 'to': [to], 'subject': subject, 'text': text}).encode()
    req = urllib.request.Request('https://api.resend.com/emails', data=body, headers={
        'Authorization': 'Bearer ' + os.environ['RESEND_API_KEY'].strip(), 'Content-Type': 'application/json', 'User-Agent': 'qlcl/1.0'})
    try:
        with urllib.request.urlopen(req, timeout=8):
            pass
    except Exception as e:  # noqa: BLE001
        log.warning(f'Không gửi được thư mời: {e!r}')
