import base64
import logging
import math
import time
from datetime import date, datetime, time as dt_time, timedelta
from decimal import Decimal
from typing import Any, Literal

import mysql.connector
from fastapi import APIRouter, Depends
from fastapi.responses import JSONResponse
from mysql.connector.connection import MySQLConnection
from mysql.connector.constants import FieldType
from pydantic import BaseModel, ConfigDict, Field

from database import get_db_connection

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/api")

ALLOWED_PROCEDURES = {
    "pcc dragon fly v6_search": "PCC Dragon Fly v6_search",
}
READ_ONLY_KEYWORDS = {"SELECT", "SHOW", "DESCRIBE", "DESC", "EXPLAIN", "WITH"}


class QueryRequest(BaseModel):
    model_config = ConfigDict(json_schema_extra={"examples": [{
        "sql": "SELECT * FROM `10nc_based Query` WHERE `10NC` = %s",
        "params": ["123456"],
    }]})
    sql: str = Field(..., min_length=1)
    params: list[Any] = Field(default_factory=list)
    placeholder_style: Literal["pyformat", "qmark"] = "pyformat"


class ProcedureRequest(BaseModel):
    model_config = ConfigDict(json_schema_extra={"examples": [{
        "procedure": "PCC Dragon Fly v6_search",
        "params": [None, None, None, None, None, None, None],
    }]})
    procedure: str = Field(..., min_length=1)
    params: list[Any] = Field(default_factory=list)


def _error(status: int, code: str, message: str) -> JSONResponse:
    return JSONResponse(
        status_code=status,
        content={"success": False, "error": {"code": code, "message": message}},
    )


def _type_name(code: int) -> str:
    try:
        return FieldType.get_info(code)
    except Exception:
        return str(code)


def _time_delta_text(value: timedelta) -> str:
    total_us = (value.days * 86400 + value.seconds) * 1_000_000 + value.microseconds
    sign = "-" if total_us < 0 else ""
    total_us = abs(total_us)
    hours, rem = divmod(total_us, 3_600_000_000)
    minutes, rem = divmod(rem, 60_000_000)
    seconds, micros = divmod(rem, 1_000_000)
    text = f"{sign}{hours:02d}:{minutes:02d}:{seconds:02d}"
    return f"{text}.{micros:06d}" if micros else text


def _json_value(value: Any, type_name: str) -> Any:
    if value is None:
        return None
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, timedelta):
        return _time_delta_text(value)
    if isinstance(value, (datetime, date, dt_time)):
        return value.isoformat()
    if isinstance(value, (bytes, bytearray)):
        return base64.b64encode(bytes(value)).decode("ascii")
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if type_name == "LONGLONG" and isinstance(value, int):
        return str(value)
    if isinstance(value, (str, int, bool)):
        return value
    return str(value)


def _prepare_sql(sql: str, params: list[Any], style: str) -> tuple[str, tuple[Any, ...] | None]:
    """Adapt qmark placeholders. mysql-connector substitutes every '%s' substring itself."""
    if style == "pyformat":
        adapted = sql
        count = adapted.count("%s")
    else:
        out: list[str] = []
        count = 0
        i = 0
        n = len(sql)
        while i < n:
            ch = sql[i]
            if ch in "'\"`":
                quote = ch
                j = i + 1
                while j < n:
                    if quote != "`" and sql[j] == "\\":
                        j += 2
                        continue
                    if sql[j] == quote:
                        if j + 1 < n and sql[j + 1] == quote:
                            j += 2
                            continue
                        j += 1
                        break
                    j += 1
                out.append(sql[i:j])
                i = j
                continue
            if ch == "#" or (ch == "-" and sql.startswith("--", i)):
                j = sql.find("\n", i)
                j = n if j < 0 else j
                out.append(sql[i:j])
                i = j
                continue
            if ch == "/" and sql.startswith("/*", i):
                end = sql.find("*/", i + 2)
                j = n if end < 0 else end + 2
                out.append(sql[i:j])
                i = j
                continue
            if ch == "?":
                count += 1
                out.append("%s")
                i += 1
                continue
            out.append(ch)
            i += 1
        adapted = "".join(out)
        if adapted.count("%s") != count:
            raise ValueError(
                "SQL contains a literal '%s' alongside placeholders; "
                "this feasibility version does not support that combination."
            )
    if count != len(params):
        raise ValueError(f"SQL has {count} placeholder(s), but {len(params)} param(s) were provided")
    return adapted, tuple(params) if params else None


def _run_readonly(conn: MySQLConnection, sql: str, params: tuple[Any, ...] | None) -> dict[str, Any]:
    started = time.perf_counter()
    cursor = conn.cursor()
    perf = {}
    try:
        t = time.perf_counter()
        conn.start_transaction(readonly=True)
        perf["transaction_start"] = time.perf_counter() - t
        t = time.perf_counter()
        if params is None:
            cursor.execute(sql)
        else:
            cursor.execute(sql, params)
        perf["sql_execute"] = time.perf_counter() - t
        t = time.perf_counter()
        columns = [
            {"name": str(desc[0]), "type": _type_name(desc[1])}
            for desc in (cursor.description or [])
        ]
        perf["metadata"] = time.perf_counter() - t
        rows: list[list[Any]] = []
        t = time.perf_counter()
        raw_rows = cursor.fetchall() if columns else []
        perf["fetch_rows"] = time.perf_counter() - t
        t = time.perf_counter()
        if columns:
            types = [column["type"] for column in columns]
            for row in raw_rows:
                rows.append([_json_value(value, types[i]) for i, value in enumerate(row)])
        perf["data_conversion"] = time.perf_counter() - t
        t = time.perf_counter()
        while cursor.nextset():
            if cursor.with_rows:
                cursor.fetchall()
        perf["remaining_resultsets"] = time.perf_counter() - t
        elapsed = round(time.perf_counter() - started, 6)
        logger.info("[PERF] rows=%d fields=%d db_total=%.3fs stages=%s", len(rows), len(columns), elapsed, {k: round(x, 3) for k, x in perf.items()})
        return {
            "success": True,
            "columns": columns,
            "rows": rows,
            "row_count": len(rows),
            "field_count": len(columns),
            "elapsed_seconds": elapsed,
        }
    finally:
        t = time.perf_counter()
        try:
            cursor.close()
        except Exception:
            logger.exception("Failed to close cursor")
        logger.info("[PERF] cursor_close=%.3fs", time.perf_counter() - t)
        t = time.perf_counter()
        try:
            conn.rollback()
        except Exception:
            logger.exception("Failed to roll back read-only transaction")
        logger.info("[PERF] rollback=%.3fs", time.perf_counter() - t)


def measured_json_response(result):
    t = time.perf_counter()
    response = JSONResponse(content=result)
    elapsed = time.perf_counter() - t
    response.headers["X-JSON-Serialization-Ms"] = str(round(elapsed * 1000, 2))
    logger.info("[PERF] json_serialization=%.3fs response_bytes=%d", elapsed, len(response.body))
    return response


@router.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@router.get("/database-health")
def database_health(conn: MySQLConnection = Depends(get_db_connection)) -> JSONResponse:
    try:
        result = _run_readonly(conn, "SELECT 1", None)
        return JSONResponse(content={
            "success": True,
            "status": "ok",
            "elapsed_seconds": result["elapsed_seconds"],
        })
    except mysql.connector.Error as exc:
        logger.exception("Database health check failed")
        return _error(503, "DATABASE_UNAVAILABLE", f"Database health check failed: {getattr(exc, 'msg', str(exc))}")


@router.post("/query")
def query(payload: QueryRequest, conn: MySQLConnection = Depends(get_db_connection)) -> JSONResponse:
    sql = payload.sql.strip()
    first_word = sql.split(None, 1)[0].upper() if sql else ""
    if first_word not in READ_ONLY_KEYWORDS:
        return _error(
            400,
            "QUERY_NOT_ALLOWED",
            "Only read-only SQL is accepted (SELECT, SHOW, DESCRIBE, DESC, EXPLAIN, WITH).",
        )
    try:
        adapted_sql, params = _prepare_sql(sql, payload.params, payload.placeholder_style)
        return measured_json_response(_run_readonly(conn, adapted_sql, params))
    except ValueError as exc:
        return _error(400, "INVALID_REQUEST", str(exc))
    except mysql.connector.Error as exc:
        logger.exception("Query failed")
        return _error(500, "DATABASE_ERROR", f"Database query failed: {getattr(exc, 'msg', str(exc))}")


@router.post("/procedure")
def procedure(payload: ProcedureRequest, conn: MySQLConnection = Depends(get_db_connection)) -> JSONResponse:
    canonical = ALLOWED_PROCEDURES.get(payload.procedure.strip().lower())
    if canonical is None:
        return _error(403, "PROCEDURE_NOT_ALLOWED", "Stored procedure is not in the allowlist.")
    placeholders = ", ".join(["%s"] * len(payload.params))
    call_sql = f"CALL `{canonical.replace('`', '``')}`({placeholders})"
    try:
        params = tuple(payload.params) if payload.params else None
        return measured_json_response(_run_readonly(conn, call_sql, params))
    except mysql.connector.Error as exc:
        logger.exception("Stored procedure failed: %s", canonical)
        return _error(500, "DATABASE_ERROR", f"Stored procedure failed: {getattr(exc, 'msg', str(exc))}")


def register_routes(app):
    app.include_router(router)
