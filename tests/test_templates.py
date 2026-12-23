"""Mẫu Word riêng của dự án: lưu, đọc, xóa, chặn file sai và người ngoài."""
import base64

from .conftest import make_user


def test_mau_word(client):
    a, b = make_user('mau1@test.vn')[1], make_user('mau2@test.vn')[1]
    r = client.post('/api/projects', json={'name': 'P', 'data': {}}, headers=a)
    assert r.status_code == 200, r.text
    pid = r.json()['id']
    url = f'/api/projects/{pid}/templates'
    ok = {'name': 'm.docx', 'content': base64.b64encode(b'PK\x03\x04x').decode()}
    assert client.put(url + '/PYC', json=ok, headers=a).status_code == 200
    assert client.put(url + '/SAI', json=ok, headers=a).status_code == 400
    assert client.put(url + '/PYC', json={'content': 'aGVsbG8='}, headers=a).status_code == 400
    assert client.get(url, headers=a).json() == [{'code': 'PYC', 'name': 'm.docx'}]
    assert client.get(url + '/PYC', headers=a).json()['content'] == ok['content']
    assert client.get(url, headers=b).status_code == 403
    assert client.delete(url + '/PYC', headers=a).status_code == 200
    assert client.get(url + '/PYC', headers=a).status_code == 404
