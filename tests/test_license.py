"""Bản quyền: giới hạn bản miễn phí và kích hoạt."""
from app import db
from app.core import auth

from .conftest import make_user


def test_ban_quyen(client):
    c = client
    uid, u = make_user('mua@test.vn')
    for i in range(2):
        assert c.post('/api/projects', headers=u, json={'name': f'DA {i}'}).status_code == 200
    assert c.post('/api/projects', headers=u, json={'name': 'DA 3'}).status_code == 402
    for left in (2, 1, 0):
        assert c.post('/api/export-slot', headers=u).json() == {'max_pages': 10, 'left': left}
    assert c.post('/api/export-slot', headers=u).status_code == 402

    db.run("select public.activate_pro('mua@test.vn', '1m')")
    auth.forget_profile(uid)
    assert c.get('/api/auth/me', headers=u).json()['user']['pro'] is True
    dev = [{**u, 'X-Device-Id': f'device-000{i}'} for i in range(3)]
    assert c.post('/api/projects', headers=dev[0], json={'name': 'DA 3'}).status_code == 200
    assert c.post('/api/export-slot', headers=dev[1]).json()['max_pages'] is None
    assert c.get('/api/projects', headers=dev[2]).status_code == 403
    rows = c.get('/api/projects', headers=dev[0]).json()
    assert rows and all(r['can_edit'] for r in rows)


def test_xuat_khi_thieu_cot_dem(client):
    _, u = make_user('thieucot@test.vn')
    db.run('alter table public.profiles drop column export_on, drop column export_count')
    assert client.post('/api/export-slot', headers=u).json() == {'max_pages': 10, 'left': 2}


def test_kich_hoat_lai_khong_cong_don(client):
    make_user('lai@test.vn')
    for _ in range(3):
        db.run("select public.activate_pro('lai@test.vn', '1y')")
    r = db.one("select pro_until <= now() + interval '1 year' as ok from public.profiles where email='lai@test.vn'")
    assert r['ok']
