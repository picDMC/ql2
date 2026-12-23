"""Test API với PostgreSQL thật: đặt TEST_DATABASE_URL (CI dùng service postgres; không đặt thì bỏ qua các test cần DB).
Supabase Auth được thay bằng hàm xác thực giả: token có dạng  t|<uuid>|<email>."""
import os
import pathlib

import pytest

DB_URL = os.environ.get('TEST_DATABASE_URL', '')
if DB_URL:
    os.environ['DATABASE_URL'] = DB_URL
os.environ['ADMIN_EMAILS'] = 'admin@test.vn'

STUB_AUTH = """
create schema if not exists auth;
create table if not exists auth.users (id uuid primary key, email text, raw_user_meta_data jsonb default '{}'::jsonb);
create or replace function auth.uid() returns uuid language sql stable as $$ select null::uuid $$;
"""
RESET = "drop table if exists public.comments, public.project_templates, public.project_invites; truncate public.audit, public.documents, public.project_members, public.projects"


@pytest.fixture(scope='session')
def dbready():
    if not DB_URL:
        pytest.skip('Không có TEST_DATABASE_URL')
    import psycopg
    sql = (pathlib.Path(__file__).resolve().parent.parent / 'scripts' / 'migrations' / '001_init.sql').read_text(encoding='utf-8')
    with psycopg.connect(DB_URL, autocommit=True) as c:
        c.execute('drop schema if exists public cascade; create schema public;')   # CSDL thử, không phải Supabase thật
        c.execute(STUB_AUTH)
        c.execute('truncate auth.users')
        c.execute(sql)
        c.execute('do $$ begin create role anon; exception when duplicate_object then null; end $$; do $$ begin create role authenticated; exception when duplicate_object then null; end $$')
        c.execute((pathlib.Path(__file__).resolve().parent.parent / 'scripts' / 'migrations' / '005_license.sql').read_text(encoding='utf-8'))
    return True


@pytest.fixture()
def client(dbready, monkeypatch):
    from fastapi.testclient import TestClient

    from app import db
    from app.core import auth
    from app.main import app

    def fake_verify(token):
        kind, uid, email = token.split('|')
        if kind != 't':
            from fastapi import HTTPException
            raise HTTPException(401, 'token sai')
        return uid, email, email.split('@')[0]
    monkeypatch.setattr(auth, '_verify', fake_verify)
    db.run(RESET.split(';')[0])
    db.run(RESET.split(';')[1])
    monkeypatch.setattr('app.routers.api._comments_ready', False)
    monkeypatch.setattr('app.routers.api._invites_ready', False)
    from app.core.config import limiter
    limiter.reset()
    from app.routers.api import _ensure_invites
    _ensure_invites()
    return TestClient(app)


def make_user(email):
    """Tạo người dùng trong auth.users (trigger sinh profiles) và trả header Bearer."""
    import uuid

    from app import db
    uid = str(uuid.uuid4())
    db.run('insert into auth.users (id, email) values (%s,%s) on conflict do nothing', (uid, email))
    return uid, {'Authorization': f'Bearer t|{uid}|{email}', 'X-Device-Id': uid,
                 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0) Chrome/120 Safari/537'}


def join(c, pid, manager, member, email, party='nttc'):
    """Mời rồi chấp nhận."""
    assert c.post(f'/api/projects/{pid}/members', headers=manager, json={'email': email, 'party': party}).status_code == 200
    iid = c.get('/api/invites', headers=member).json()[0]['id']
    assert c.post(f'/api/invites/{iid}/accept', headers=member).status_code == 200
