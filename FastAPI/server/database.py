import time
import logging
import os
import threading
from pathlib import Path

from dotenv import load_dotenv
from mysql.connector.pooling import MySQLConnectionPool

load_dotenv(Path(__file__).with_name(".env"))

_pool = None
_pool_lock = threading.Lock()


def get_pool() -> MySQLConnectionPool:
    """Create the pool lazily so configuration errors surface as API errors."""
    global _pool
    if _pool is None:
        with _pool_lock:
            if _pool is None:
                _pool = MySQLConnectionPool(
                    pool_name="tulip_gateway",
                    pool_size=int(os.getenv("DB_POOL_SIZE", "5")),
                    pool_reset_session=True,
                    host=os.environ["DB_HOST"],
                    port=int(os.getenv("DB_PORT", "3306")),
                    user=os.environ["DB_USER"],
                    password=os.environ["DB_PASSWORD"],
                    database=os.environ["DB_NAME"],
                    charset="utf8mb4",
                    autocommit=False,
                )
    return _pool


def get_db_connection():
    t = time.perf_counter()
    pool = get_pool()
    logging.getLogger(__name__).info("[PERF] pool_access=%.3fs", time.perf_counter() - t)
    t = time.perf_counter()
    connection = pool.get_connection()
    logging.getLogger(__name__).info("[PERF] connection_acquire=%.3fs", time.perf_counter() - t)
    try:
        yield connection
    finally:
        t = time.perf_counter()
        try:
            connection.close()
        except Exception:
            pass
        logging.getLogger(__name__).info("[PERF] connection_return=%.3fs", time.perf_counter() - t)
