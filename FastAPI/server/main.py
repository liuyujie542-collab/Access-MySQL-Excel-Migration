import time
import logging

import mysql.connector
from fastapi import FastAPI, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse

from api import register_routes

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
logger = logging.getLogger(__name__)

app = FastAPI(title="Tulip Generic Database Gateway", version="0.1.0")
register_routes(app)


@app.middleware("http")
async def performance_middleware(request: Request, call_next):
    t = time.perf_counter()
    response = await call_next(request)
    elapsed = time.perf_counter() - t
    response.headers["X-Server-Processing-Ms"] = str(round(elapsed * 1000, 2))
    logger.info("[PERF] %s %s status=%s response_ready=%.3fs", request.method, request.url.path, response.status_code, elapsed)
    return response


def _error(status: int, code: str, message: str) -> JSONResponse:
    return JSONResponse(
        status_code=status,
        content={"success": False, "error": {"code": code, "message": message}},
    )


@app.exception_handler(RequestValidationError)
async def validation_error(request: Request, exc: RequestValidationError):
    details = "; ".join(
        f"{'.'.join(str(part) for part in err.get('loc', []))}: {err.get('msg', 'Invalid value')}"
        for err in exc.errors()
    )
    return _error(422, "VALIDATION_ERROR", details or "Invalid request")


@app.exception_handler(mysql.connector.Error)
async def database_unavailable(request: Request, exc: mysql.connector.Error):
    logger.exception("Database connection error")
    return _error(503, "DATABASE_UNAVAILABLE", "Database connection is unavailable")


@app.exception_handler(Exception)
async def unexpected_error(request: Request, exc: Exception):
    logger.exception("Unhandled error")
    return _error(500, "INTERNAL_ERROR", "Internal server error")


@app.get("/")
def home():
    return {"service": "Tulip Generic Database Gateway", "docs": "/docs"}
