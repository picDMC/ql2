"""Kết nối Supabase PostgreSQL (connection pool). Đặt DATABASE_URL (Supabase → Connect → Session pooler) trong Render → Environment."""
import logging
import os
import threading
import time
from contextlib import contextmanager

from psycopg.rows import dict_row
from psycopg_pool import ConnectionPool

_pool = None
_pool_lock = threading.Lock()
_log = logging.getLogger(__name__)
_FRESH = float(os.getenv("DB_CHECK_FRESH", "45"))   # kết nối vừa dùng trong 45 giây thì khỏi SELECT 1 kiểm tra


def _check(conn):
    last = getattr(conn, "_ql_last_used", 0.0)
    if last and time.monotonic() - last < _FRESH:
        return
    ConnectionPool.check_connection(conn)


def _get_pool():
    global _pool
    if _pool is not None:
        return _pool
    with _pool_lock:
        if _pool is None:
            url = os.getenv("DATABASE_URL", "").strip()
            if not url:
                raise RuntimeError("DATABASE_URL chưa được cấu hình. Thêm connection string PostgreSQL của Supabase vào Render → Environment Variables.")
            _pool = ConnectionPool(
                conninfo=url,
                min_size=int(os.getenv("DB_POOL_MIN", "2")),
                max_size=int(os.getenv("DB_POOL_MAX", "5")),
                kwargs={"row_factory": dict_row, "prepare_threshold": None, "autocommit": True},   # pooler của Supabase (pgbouncer) không hỗ trợ prepared statement
                max_idle=float(os.getenv("DB_POOL_MAX_IDLE", "300")),
                max_lifetime=float(os.getenv("DB_POOL_MAX_LIFETIME", "1800")),
                check=_check,
                open=False,
            )
            _pool.open(wait=False)
    return _pool


def warm_pool():
    """Mở sẵn kết nối khi khởi động để request đầu tiên không phải chờ bắt tay TLS tới CSDL."""
    if os.getenv("DATABASE_URL", "").strip():
        try:
            _get_pool()
        except Exception:   # noqa: BLE001
            _log.warning("Chưa mở sẵn được kết nối CSDL", exc_info=True)


@contextmanager
def get_conn():
    """Yield một kết nối từ pool (autocommit: mỗi truy vấn 1 lượt đi-về, không BEGIN/COMMIT), dùng xong trả lại pool."""
    with _get_pool().connection() as conn:
        yield conn
        try:
            conn._ql_last_used = time.monotonic()
        except Exception:   # noqa: BLE001
            pass


@contextmanager
def tx():
    """Nhiều lệnh trong 1 giao dịch: lỗi thì hoàn tác tất cả."""
    with get_conn() as c, c.transaction():
        yield c


def all_(sql, params=()):
    with get_conn() as c:
        return c.execute(sql, params).fetchall()


def one(sql, params=()):
    with get_conn() as c:
        return c.execute(sql, params).fetchone()


def run(sql, params=()):
    """Chạy lệnh ghi, trả số dòng bị ảnh hưởng."""
    with get_conn() as c:
        return c.execute(sql, params).rowcount


def db_ping():
    with get_conn() as c:
        return c.execute("SELECT current_database() AS database").fetchone()["database"]


def close_pool():
    global _pool
    if _pool is not None:
        _pool.close()
        _pool = None
