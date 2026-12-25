"""Kiểm tra API: đăng nhập (Bearer), phân quyền, lưu tự động, xung đột phiên bản, in hàng loạt."""
from .conftest import join, make_user


def test_toan_bo_luong(client):
    c = client
    _, admin = make_user('admin@test.vn')
    gs_id, gs = make_user('gs@test.vn')
    tc_id, tc = make_user('tc@test.vn')

    assert c.get('/api/projects').status_code == 401                                   # chưa đăng nhập
    assert c.get('/api/projects', headers={'Authorization': 'Bearer x|1|a@b.c'}).status_code == 401   # token sai
    me = c.get('/api/auth/me', headers=admin).json()['user']
    assert me['role'] == 'admin' and me['email'] == 'admin@test.vn'                    # ADMIN_EMAILS => quản trị
    assert c.get('/api/auth/me', headers=gs).json()['user']['role'] == 'user'
    assert c.get('/api/users', headers=gs).status_code == 403
    assert len(c.get('/api/users', headers=admin).json()) == 3
    assert me['manage_users'] is True
    assert c.patch(f'/api/users/{gs_id}', headers=admin, json={'role': 'admin'}).json()['role'] == 'user'   # chỉ ADMIN_EMAILS
    assert c.get('/api/auth/me', headers=gs).json()['user']['manage_users'] is False
    assert c.patch(f'/api/users/{tc_id}', headers=gs, json={'role': 'admin'}).status_code == 403

    p = c.post('/api/projects', headers=admin, json={'name': 'Dự án thử', 'data': {'du_an': 'X'}}).json()
    assert p['id']
    assert c.get(f'/api/projects/{p["id"]}', headers=gs).status_code == 403            # người ngoài dự án
    join(c, p['id'], admin, gs, 'gs@test.vn', 'tvgs')
    join(c, p['id'], admin, tc, 'tc@test.vn')
    assert len(c.get(f'/api/projects/{p["id"]}/members', headers=gs).json()) == 3

    def mk(code, pile):
        r = c.post(f'/api/projects/{p["id"]}/documents', headers=admin, json={'template_code': code, 'number': '01', 'data': {'f': {'doi_tuong_coc_so': pile}}})
        assert r.status_code == 200, r.text
        return r.json()
    d1 = mk('NT-CKN-01', 'C01')
    assert d1['version'] == 1
    sv = c.put(f'/api/documents/{d1["id"]}', headers=admin, json={'version': 1, 'number': '01/BBNT', 'data': {'f': {'doi_tuong_coc_so': 'C01', 'x': 1}}})
    assert sv.status_code == 200 and sv.json()['version'] == 2                         # tự động lưu tăng phiên bản
    cf = c.put(f'/api/documents/{d1["id"]}', headers=admin, json={'version': 1, 'number': '01', 'data': {'f': {}}})
    assert cf.status_code == 409 and cf.json()['current']['version'] == 2              # xung đột phiên bản
    assert c.post(f'/api/documents/{d1["id"]}/status', headers=admin, json={'status': 'cho_duyet'}).status_code in (404, 405)   # không còn luồng gửi duyệt
    d2 = mk('NT-CKN-02', 'C01')
    assert c.put(f'/api/documents/{d2["id"]}', headers=gs, json={'version': 1, 'number': '02', 'data': {'f': {'doi_tuong_coc_so': 'C01'}}}).status_code == 403   # không phải admin

    pr = c.get(f'/api/projects/{p["id"]}/print?templates=NT-CKN-01,NT-CKN-02', headers=admin).json()
    assert len(pr) == 2 and pr[0]['template_code'] == 'NT-CKN-01' and pr[0]['data']   # in hàng loạt đúng thứ tự
    assert c.post(f'/api/projects/{p["id"]}/documents', headers=admin, json={'template_code': 'TN-CKN-01'}).status_code == 400
    assert c.put(f'/api/projects/{p["id"]}', headers=gs, json={'name': 'đổi', 'data': {}}).status_code == 403
    url = f'/api/projects/{p["id"]}/sheets'
    bang = {'tiendo': [{'ten': 'Đào móng'}]}
    assert c.put(url, headers=admin, json={'version': 0, 'bang': bang}).json()['version'] == 1
    assert c.put(url, headers=admin, json={'version': 0, 'bang': bang}).status_code == 409             # xung đột phiên bản
    kept = c.put(f'/api/projects/{p["id"]}', headers=admin, json={'name': 'Dự án thử', 'data': {'du_an': 'Y'}, 'version': 0}).json()
    assert kept['data']['bang']['tiendo'] == bang['tiendo']                                        # sửa thông tin không mất bảng
    ex = c.post(f'/api/projects/{p["id"]}/export', headers=tc)
    assert ex.status_code == 200 and ex.json()['documents']
    assert c.delete(f'/api/documents/{d2["id"]}', headers=admin).status_code == 200
    assert len(c.get(f'/api/projects/{p["id"]}/documents', headers=gs).json()) == 1
    assert c.get('/api/documents/' + d1['id'], headers=gs).json()['updated_by_name'] == 'admin'

    # tài khoản không phải admin: không tạo/sửa được, chỉ xem và bình luận theo vai trò
    assert c.post('/api/projects', headers=gs, json={'name': 'X'}).status_code == 200
    assert c.post(f'/api/projects/{p["id"]}/documents', headers=gs, json={'template_code': 'NT-CKN-01'}).status_code == 403
    assert c.put(url, headers=gs, json={'version': 1, 'bang': bang}).status_code == 403
    assert c.delete(f'/api/documents/{d1["id"]}', headers=gs).status_code == 403
    cm = f'/api/projects/{p["id"]}/comments'
    assert c.post(cm, headers=gs, json={'body': 'Đề nghị bổ sung', 'document_id': d1['id']}).status_code == 200
    assert c.post(cm, headers=tc, json={'body': 'x'}).status_code == 403                  # nhà thầu chỉ xem
    assert c.post(cm, headers=gs, json={'body': ' '}).status_code == 400
    assert c.post(cm, headers=gs, json={'body': 'x', 'document_id': 'khac'}).status_code == 404
    seen = c.get(cm, headers=tc).json()
    assert seen['can_comment'] is False and seen['items'][0]['party'] == 'tvgs'

    # khóa tài khoản
    assert c.patch(f'/api/users/{tc_id}', headers=admin, json={'active': False}).status_code == 200
    assert c.get('/api/projects', headers=tc).status_code == 403
    admin_id = me['id']
    assert c.patch(f'/api/users/{admin_id}', headers=admin, json={'active': False}).status_code == 400   # không tự khóa mình
    dv = c.get('/api/my-devices', headers=gs)
    assert dv.status_code == 200
    again = c.get('/api/my-devices', headers=gs).json()['devices']
    assert len(again) == 1 and again[0]['current'] and again[0]['label'].startswith('Chrome')   # thiết bị được ghi nhận
    assert c.get('/api/health').json()['ok'] is True


def test_mat_khau_tam(client, monkeypatch):
    monkeypatch.setenv('ADMIN_EMAILS', 'qtmk@test.vn')
    _, admin = make_user('qtmk@test.vn')
    uid, u = make_user('quen@test.vn')
    calls = []
    monkeypatch.setattr('app.routers.api.set_password', lambda i, p: calls.append((i, p)))
    url = f'/api/users/{uid}/temp-password'
    assert client.post(url).status_code == 401
    assert client.post(url, headers=u).status_code == 403                       # chỉ ADMIN_EMAILS
    r = client.post(url, headers=admin)
    assert r.status_code == 200 and calls == [(uid, r.json()['password'])] and len(calls[0][1]) == 12
    me = client.get('/api/auth/me', headers=admin).json()['user']
    assert client.post(f'/api/users/{me["id"]}/temp-password', headers=admin).status_code == 400


def test_luu_bang_tinh_giu_nguyen_phan_khac(client):
    """Lưu bảng tính không đọc lại cả khối dữ liệu: phần ngoài bảng phải còn nguyên, kể cả khi dữ liệu có ký tự lạ."""
    _, a = make_user('bang@test.vn')
    info = {'du_an': 'Cầu "Đỏ"', 'nhan_su': [{'ho_ten': 'A', 'ky': True}], 'so': 1.5}
    p = client.post('/api/projects', headers=a, json={'name': 'P', 'data': info}).json()
    url = f'/api/projects/{p["id"]}'
    for ver, text in enumerate(['thường', 'có \x00 lạ', 'thường lại']):
        assert client.put(url + '/sheets', headers=a, json={'version': ver, 'bang': {'vatlieu': [{'ten': text}]}}).json() == {'version': ver + 1}
        got = client.get(url, headers=a).json()
        assert got['data'] == {**info, 'bang': {'vatlieu': [{'ten': text}], 'v': ver + 1}}
        assert got['can_edit'] is True and got['can_delete'] is True and got['name'] == 'P'
    assert client.put(url + '/sheets', headers=a, json={'version': 1, 'bang': {}}).status_code == 409
    lite = client.put(url, headers=a, json={'name': 'P', 'data': {**info, 'so': 2}, 'version': 0, 'lite': True}).json()
    assert lite['data'] == {'_iv': 1}
    assert client.get(url, headers=a).json()['data'] == {**info, 'so': 2, '_iv': 1, 'bang': {'vatlieu': [{'ten': 'thường lại'}], 'v': 3}}
    for body in ({'f': {'so_hieu_coc': 'C1'}, 't': {}}, {'f': {'so_hieu_coc': 'C2', 'x': '\x00'}}, {}):
        assert client.post(url + '/documents', headers=a, json={'template_code': 'NT-CKN-01', 'data': body}).status_code == 200
        assert client.get(url + '/documents', headers=a).status_code == 200
    assert [d['label'] for d in client.get(url + '/documents', headers=a).json()] == ['Cọc C1', 'Cọc C2', '']
    today = client.get(url + '/documents', headers=a).json()[0]['updated_at'][:10]
    assert len(client.get(f'{url}/print?from={today}&to={today}', headers=a).json()) == 3
    assert client.get(f'{url}/print?to=2020-01-01', headers=a).json() == []


def test_han_muc_gui_ve_giao_dien(client):
    _, u = make_user('hanmuc@test.vn')
    pub = client.get('/api/limits').json()                                             # bảng giá cho khách: không cần đăng nhập
    assert pub['free_projects'] == 2 and pub['pro_members'] == 20
    assert client.get('/api/auth/me', headers=u).json()['user']['limits'] == pub
