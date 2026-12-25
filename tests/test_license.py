"""Bản quyền: giới hạn bản miễn phí và kích hoạt."""
from app import db
from app.core import auth

from .conftest import join, make_user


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
    assert c.get('/api/projects', headers=dev[2]).status_code == 200                                    # máy vào sau được dùng
    out = c.get('/api/projects', headers=dev[0])
    assert out.status_code == 403 and out.json()['code'] == 'device'                                    # máy vào sớm nhất bị đẩy ra ngay
    assert c.get('/api/projects', headers=dev[1]).status_code == 200                                    # Pro: 2 thiết bị
    assert c.post('/api/my-devices/use-here', headers=dev[0]).status_code == 200                        # dùng tiếp trên máy này
    assert [c.get('/api/projects', headers=d).status_code for d in dev] == [200, 403, 200]
    rows = c.get('/api/projects', headers=dev[0]).json()
    assert rows and all(r['can_edit'] for r in rows)


def test_kich_hoat_lai_khong_cong_don(client):
    make_user('lai@test.vn')
    for _ in range(3):
        db.run("select public.activate_pro('lai@test.vn', '1y')")
    r = db.one("select pro_until <= now() + interval '1 year' as ok from public.profiles where email='lai@test.vn'")
    assert r['ok']


def test_han_muc_free(client):
    c = client
    _, chu = make_user('chu@test.vn')
    tv = [make_user(f'tv{i}@test.vn')[1] for i in range(3)]
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    url = f'/api/projects/{pid}/members'
    join(c, pid, chu, tv[0], 'tv0@test.vn')
    assert c.post(url, headers=chu, json={'email': 'tv1@test.vn'}).status_code == 200
    assert c.post(url, headers=chu, json={'email': 'tv2@test.vn'}).status_code == 402                   # lời mời chờ cũng chiếm chỗ
    assert c.post(url, headers=chu, json={'email': 'tv0@test.vn', 'party': 'tvgs'}).status_code == 200   # đổi vai trò không tính thêm
    assert c.get('/api/projects', headers={**chu, 'X-Device-Id': 'may-thu-hai'}).status_code == 200     # Free: 1 thiết bị, máy sau đẩy máy trước
    assert c.get('/api/projects', headers=chu).status_code == 403


def test_loi_moi(client):
    c = client
    _, chu = make_user('chu3@test.vn')
    _, khach = make_user('co@test.vn')
    _, ke_la = make_user('la@test.vn')
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    url = f'/api/projects/{pid}/members'
    a = c.post(url, headers=chu, json={'email': 'co@test.vn'})
    b = c.post(url, headers=chu, json={'email': 'chua-dang-ky@test.vn'})
    assert (a.status_code, a.json()) == (b.status_code, b.json())                       # không lộ email đã đăng ký
    assert len(c.get(url, headers=chu).json()) == 1                                     # chưa đồng ý thì chưa vào dự án
    assert c.get(f'/api/projects/{pid}', headers=khach).status_code == 403
    iid = c.get('/api/invites', headers=khach).json()[0]['id']
    assert c.post(f'/api/invites/{iid}/accept', headers=ke_la).status_code == 404       # sai email
    assert c.delete(f'/api/invites/{iid}', headers=ke_la).status_code == 403
    assert c.post(f'/api/invites/{iid}/accept', headers=khach).status_code == 200
    assert c.post(f'/api/invites/{iid}/accept', headers=khach).status_code == 404       # dùng 1 lần


def test_in_va_sao_luu_bi_gioi_han(client):
    c = client
    _, u = make_user('in@test.vn')
    pid = c.post('/api/projects', headers=u, json={'name': 'P'}).json()['id']
    for i in range(12):
        assert c.post(f'/api/projects/{pid}/documents', headers=u, json={'template_code': 'NT-CKN-01', 'number': str(i)}).status_code == 200
    seen = c.get(f'/api/projects/{pid}/print', headers=u).json()
    assert len(seen) == 12 and all('data' not in d for d in seen)
    r = c.post(f'/api/projects/{pid}/print', headers=u).json()
    assert (len(r['docs']), r['total'], r['left']) == (10, 12, 2)
    e = c.post(f'/api/projects/{pid}/export', headers=u).json()
    assert len(e['documents']) == 10 and e['truncated']
    assert c.post(f'/api/projects/{pid}/print', headers=u).status_code == 200
    assert c.post(f'/api/projects/{pid}/print', headers=u).status_code == 402
    assert c.post(f'/api/projects/{pid}/export', headers=u).status_code == 402
    assert c.get(f'/api/projects/{pid}/export', headers=u).status_code == 405


def test_vai_tro_va_quan_tri(client, monkeypatch):
    monkeypatch.setenv('ADMIN_EMAILS', 'sep@test.vn')
    c = client
    chu_id, chu = make_user('chu2@test.vn')
    _, qt = make_user('qt@test.vn')
    _, admin = make_user('sep@test.vn')
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    join(c, pid, chu, qt, 'qt@test.vn', 'quan_tri')
    assert c.put(f'/api/projects/{pid}', headers=qt, json={'name': 'Q', 'version': 0}).status_code == 200
    assert c.put(f'/api/projects/{pid}', headers=qt, json={'name': 'R', 'version': 0}).status_code == 409   # bản cũ không ghi đè được
    assert c.post('/api/projects', headers=qt, content=b'x' * (6 * 1024 * 1024)).status_code == 413
    assert c.delete(f'/api/projects/{pid}', headers=qt).status_code == 403
    assert c.delete(f'/api/projects/{pid}/members/{chu_id}', headers=qt).status_code == 400
    db.run("update public.profiles set role='admin' where id=%s", (chu_id,))
    auth.forget_profile(chu_id)
    assert c.get('/api/auth/me', headers=chu).json()['user']['role'] == 'user'                          # CSDL không cấp quyền admin
    assert c.get(f'/api/projects/{pid}', headers=admin).status_code == 200
    auth.flush_audit()
    assert db.one("select count(*) as n from public.audit where action='admin_view' and ref=%s", (pid,))['n'] == 1


def test_quyen_xoa_du_an(client):
    c = client
    _, chu = make_user('chu4@test.vn')
    _, qt = make_user('qt4@test.vn')
    pid = c.post('/api/projects', headers=chu, json={'name': 'P'}).json()['id']
    join(c, pid, chu, qt, 'qt4@test.vn', 'quan_tri')
    assert c.get(f'/api/projects/{pid}', headers=qt).json()['can_delete'] is False
    assert c.get(f'/api/projects/{pid}', headers=chu).json()['can_delete'] is True
    assert c.delete(f'/api/projects/{pid}', headers=chu).status_code == 200
    assert c.get(f'/api/projects/{pid}', headers=chu).status_code == 404
