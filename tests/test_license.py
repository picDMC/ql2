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
    dev = [u] + [{**u, 'X-Device-Id': f'device-000{i}'} for i in range(1, 3)]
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


def test_han_muc_free(client):
    c = client
    _, chu = make_user('chu@test.vn')
    ids = [make_user(f'tv{i}@test.vn')[0] for i in range(3)]
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    url = f'/api/projects/{pid}/members'
    for i in (0, 1):
        assert c.post(url, headers=chu, json={'email': f'tv{i}@test.vn'}).status_code == 200
    assert c.post(url, headers=chu, json={'email': 'tv1@test.vn', 'party': 'tvgs'}).status_code == 200   # đổi vai trò không tính thêm
    assert c.post(url, headers=chu, json={'email': 'tv2@test.vn'}).status_code == 402
    assert c.put(f'{url}/{ids[2]}', headers=chu, json={'party': 'nttc'}).status_code == 404             # không lách qua PUT
    assert c.get('/api/projects', headers={**chu, 'X-Device-Id': 'may-thu-hai'}).status_code == 403     # Free: 1 thiết bị


def test_vai_tro_va_quan_tri(client, monkeypatch):
    monkeypatch.setenv('ADMIN_EMAILS', 'sep@test.vn')
    c = client
    chu_id, chu = make_user('chu2@test.vn')
    _, qt = make_user('qt@test.vn')
    _, admin = make_user('sep@test.vn')
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    assert c.post(f'/api/projects/{pid}/members', headers=chu, json={'email': 'qt@test.vn', 'party': 'quan_tri'}).status_code == 200
    assert c.put(f'/api/projects/{pid}', headers=qt, json={'name': 'Q'}).status_code == 200
    assert c.delete(f'/api/projects/{pid}', headers=qt).status_code == 403
    assert c.delete(f'/api/projects/{pid}/members/{chu_id}', headers=qt).status_code == 400
    db.run("update public.profiles set role='admin' where id=%s", (chu_id,))
    auth.forget_profile(chu_id)
    assert c.get('/api/auth/me', headers=chu).json()['user']['role'] == 'user'                          # CSDL không cấp quyền admin
    assert c.get(f'/api/projects/{pid}', headers=admin).status_code == 200
    auth.flush_audit()
    assert db.one("select count(*) as n from public.audit where action='admin_view' and ref=%s", (pid,))['n'] == 1
