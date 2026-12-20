"""CORS: chỉ web đã biết; không cho tên miền *.onrender.com bất kỳ, không regex/ký tự đại diện."""
from app.core.config import ALLOWED_ORIGINS


def test_cors_chi_https_va_khong_ky_tu_dai_dien():
    assert ALLOWED_ORIGINS
    assert 'https://ke-xau.onrender.com' not in ALLOWED_ORIGINS
    assert all(o.startswith('https://') and not o.endswith('/') for o in ALLOWED_ORIGINS)
    assert not any('*' in o for o in ALLOWED_ORIGINS)
