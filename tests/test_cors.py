"""CORS: chỉ web đã biết; không cho tên miền *.onrender.com bất kỳ, không regex/ký tự đại diện."""
from app.core.config import ALLOWED_ORIGINS


def test_cors_chi_https_va_khong_ky_tu_dai_dien():
    assert ALLOWED_ORIGINS
    assert 'https://ke-xau.onrender.com' not in ALLOWED_ORIGINS
    assert all(o.startswith('https://') and not o.endswith('/') for o in ALLOWED_ORIGINS)
    assert not any('*' in o for o in ALLOWED_ORIGINS)


def test_danh_muc_bieu_mau_dong_bo_giua_api_va_giao_dien():
    """static/data (chế độ dùng thử) và app/data (API) phải là cùng một file."""
    import pathlib
    root = pathlib.Path(__file__).resolve().parent.parent
    assert (root / 'app/data/bieu-mau-nghiem-thu.json').read_bytes() == (root / 'static/data/bieu-mau-nghiem-thu.json').read_bytes()
