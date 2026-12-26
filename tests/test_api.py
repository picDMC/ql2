"""Kiểm tra API: đăng nhập (Bearer), phân quyền, lưu tự động, xung đột phiên bản, duyệt tuần tự, in hàng loạt."""
from .conftest import make_user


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

    p = c.post('/api/projects', headers=admin, json={'name': 'Dự án thử', 'data': {'du_an': 'X'}}).json()
    assert p['id']
    assert c.get(f'/api/projects/{p["id"]}', headers=gs).status_code == 403            # người ngoài dự án
    assert c.post(f'/api/projects/{p["id"]}/members', headers=admin, json={'email': 'gs@test.vn', 'party': 'tvgs'}).status_code == 200
    assert c.post(f'/api/projects/{p["id"]}/members', headers=admin, json={'email': 'tc@test.vn', 'party': 'nttc'}).status_code == 200
    assert c.post(f'/api/projects/{p["id"]}/members', headers=admin, json={'email': 'khong@co.vn', 'party': 'nttc'}).status_code == 404
    assert len(c.get(f'/api/projects/{p["id"]}/members', headers=gs).json()) == 3

    def mk(code, pile):
        r = c.post(f'/api/projects/{p["id"]}/documents', headers=tc, json={'template_code': code, 'number': '01', 'data': {'f': {'doi_tuong_coc_so': pile}}})
        assert r.status_code == 200, r.text
        return r.json()
    d1 = mk('NT-CKN-01', 'C01')
    assert d1['version'] == 1
    sv = c.put(f'/api/documents/{d1["id"]}', headers=tc, json={'version': 1, 'number': '01/BBNT', 'data': {'f': {'doi_tuong_coc_so': 'C01', 'x': 1}}})
    assert sv.status_code == 200 and sv.json()['version'] == 2                         # tự động lưu tăng phiên bản
    cf = c.put(f'/api/documents/{d1["id"]}', headers=tc, json={'version': 1, 'number': '01', 'data': {'f': {}}})
    assert cf.status_code == 409 and cf.json()['current']['version'] == 2              # xung đột phiên bản
    assert c.post(f'/api/documents/{d1["id"]}/status', headers=tc, json={'status': 'cho_duyet'}).status_code == 200
    assert c.post(f'/api/documents/{d1["id"]}/status', headers=tc, json={'status': 'da_duyet'}).status_code == 403   # nhà thầu không tự duyệt
    assert c.put(f'/api/documents/{d1["id"]}', headers=tc, json={'version': 3, 'number': 'x', 'data': {}}).status_code == 423
    assert c.post(f'/api/documents/{d1["id"]}/status', headers=gs, json={'status': 'da_duyet'}).status_code == 200
    d2 = mk('NT-CKN-02', 'C01')
    c.post(f'/api/documents/{d2["id"]}/status', headers=tc, json={'status': 'cho_duyet'})
    assert c.post(f'/api/documents/{d2["id"]}/status', headers=gs, json={'status': 'da_duyet'}).status_code == 200
    d3 = mk('NT-CKN-04', 'C01')   # yêu cầu NT-CKN-03 đã duyệt
    c.post(f'/api/documents/{d3["id"]}/status', headers=tc, json={'status': 'cho_duyet'})
    r3 = c.post(f'/api/documents/{d3["id"]}/status', headers=gs, json={'status': 'da_duyet'})
    assert r3.status_code == 422 and 'error' in r3.json()                              # chặn khi thiếu công đoạn liền trước

    pr = c.get(f'/api/projects/{p["id"]}/print?templates=NT-CKN-01,NT-CKN-02&status=da_duyet', headers=gs).json()
    assert len(pr) == 2 and pr[0]['template_code'] == 'NT-CKN-01' and pr[0]['data']   # in hàng loạt đúng thứ tự
    assert c.post(f'/api/projects/{p["id"]}/documents', headers=tc, json={'template_code': 'TN-CKN-01'}).status_code == 400
    assert c.put(f'/api/projects/{p["id"]}', headers=gs, json={'name': 'đổi', 'data': {}}).status_code == 403
    ex = c.get(f'/api/projects/{p["id"]}/export', headers=tc)
    assert ex.status_code == 200 and 'attachment' in ex.headers['content-disposition']
    assert c.delete(f'/api/documents/{d1["id"]}', headers=tc).status_code == 423       # không xóa biên bản đã duyệt
    assert c.get('/api/documents/' + d1['id'], headers=gs).json()['updated_by_name'] == 'gs'

    # khóa tài khoản
    assert c.patch(f'/api/users/{tc_id}', headers=admin, json={'active': False}).status_code == 200
    assert c.get('/api/projects', headers=tc).status_code == 403
    admin_id = me['id']
    assert c.patch(f'/api/users/{admin_id}', headers=admin, json={'active': False}).status_code == 400   # không tự khóa mình
    assert c.get('/api/health').json()['ok'] is True
