"""Сайт ЦветОпт: главная и раздел «Брак». Живёт отдельно от программы: о Biflorica ничего не знает,
сделки присылает и рекламации забирает программа с Windows-сервера (claims/worker.py)."""

from __future__ import annotations

import hmac
from datetime import UTC, datetime
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, Response

from cvetopt.claims.store import MAX_PHOTO_BYTES, REASONS, ClaimError, Store

COOKIE = "claims_session"
_HOME = Path(__file__).with_name("home.html")
_PAGE = Path(__file__).with_name("page.html")
_INVITE = """<!DOCTYPE html><html lang="ru"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>ЦветОпт — вход</title><body style="font-family:system-ui;max-width:24rem;margin:3rem auto;padding:0 1.25rem;background:#f7f8f6;color:#18211c">
<h1>{title}</h1><p>{text}</p>{form}</body></html>"""


def create_app(data_dir: Path, sync_token: str, *, secure_cookie: bool = True) -> FastAPI:
    if len(sync_token) < 24:
        raise ValueError("CLAIMS_SYNC_TOKEN должен быть не короче 24 символов")
    store = Store(data_dir)
    app = FastAPI(title="claims", docs_url=None, redoc_url=None, openapi_url=None)
    app.state.store = store

    @app.exception_handler(ClaimError)
    async def _claim_error(_: Request, e: ClaimError) -> JSONResponse:
        return JSONResponse({"error": str(e)}, status_code=422)

    @app.middleware("http")
    async def _headers(request: Request, call_next):
        response = await call_next(request)
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["Referrer-Policy"] = "no-referrer"
        response.headers.setdefault("Cache-Control", "no-store")
        return response

    def user(request: Request) -> dict:
        found = store.user_by_session(request.cookies.get(COOKIE, ""))
        if found is None:
            raise HTTPException(401, "Нужен вход")
        return found

    def program(request: Request) -> None:
        given = request.headers.get("authorization", "")
        if not hmac.compare_digest(given.encode(), f"Bearer {sync_token}".encode()):
            raise HTTPException(401, "Неверный ключ")

    async def body_limited(request: Request, limit: int) -> bytes:
        data = bytearray()
        async for chunk in request.stream():
            data += chunk
            if len(data) > limit:
                raise HTTPException(413, "Слишком большой файл")
        return bytes(data)

    # --- вход ---
    @app.get("/i/{token}")
    async def invite(token: str) -> HTMLResponse:
        # Telegram открывает ссылку ради предпросмотра — приглашение тратит только кнопка.
        return HTMLResponse(
            _INVITE.format(
                title="ЦветОпт",
                text="Вход запомнится на этом телефоне.",
                form='<form method="post"><button style="font:inherit;font-weight:600;padding:.9rem;width:100%;border:0;'
                'border-radius:8px;background:#2c6e49;color:#fff">Войти</button></form>',
            )
        )

    @app.post("/i/{token}")
    async def accept(token: str) -> Response:
        session = store.accept_invite(token)
        if session is None:
            return HTMLResponse(
                _INVITE.format(title="Ссылка уже использована", text="Попросите новую ссылку у старшего.", form=""), 410
            )
        response = RedirectResponse("/", 303)
        response.set_cookie(COOKIE, session, max_age=400 * 86400, httponly=True, secure=secure_cookie, samesite="lax")
        return response

    # --- страница и её данные ---
    @app.get("/")
    async def home(request: Request) -> HTMLResponse:
        return _page(request, _HOME)

    @app.get("/brak")
    async def brak(request: Request) -> HTMLResponse:
        return _page(request, _PAGE)

    def _page(request: Request, path: Path) -> HTMLResponse:
        if store.user_by_session(request.cookies.get(COOKIE, "")) is None:
            return HTMLResponse(
                _INVITE.format(title="ЦветОпт", text="Откройте ссылку-приглашение, которую вам прислали.", form=""), 401
            )
        return HTMLResponse(path.read_text(encoding="utf-8"))

    @app.get("/api/state")
    async def state(request: Request) -> dict:
        me = user(request)
        return {
            "me": {"id": me["id"], "name": me["name"], "manager": bool(me["manager"])},
            "reasons": REASONS,
            "shipments": store.shipments(),
            "program_seen": store.meta("program_seen"),
            "deals_synced": store.meta("deals_synced"),
            "live": store.meta("live") == "1",
        }

    @app.get("/api/shipments/{order_id}")
    async def shipment(request: Request, order_id: int) -> dict:
        user(request)
        found = store.shipment(order_id)
        if found is None:
            raise HTTPException(404, "Нет такой поставки")
        return found

    @app.post("/api/photos")
    async def upload(request: Request) -> dict:
        me = user(request)
        body = await body_limited(request, MAX_PHOTO_BYTES)
        return {"id": await run_in_threadpool(store.add_photo, me["id"], body)}

    @app.get("/api/photos/{photo_id}")
    async def photo(request: Request, photo_id: str) -> FileResponse:
        user(request)
        return _photo(photo_id, "private, max-age=86400")

    def _photo(photo_id: str, cache: str) -> FileResponse:
        path = store.photo_path(photo_id)
        if path is None or not path.is_file():
            raise HTTPException(404, "Фото удалено")
        return FileResponse(path, headers={"Cache-Control": cache})

    @app.post("/api/entries")
    async def add_entry(request: Request) -> dict:
        me = user(request)
        return {"id": store.add_entry(me["id"], await _json(request))}

    @app.delete("/api/entries/{entry_id}")
    async def delete_entry(request: Request, entry_id: int) -> dict:
        store.delete_entry(user(request), entry_id)
        return {"ok": True}

    @app.post("/api/shipments/{order_id}/send")
    async def send(request: Request, order_id: int) -> dict:
        return {"queued": store.queue_shipment(user(request), order_id)}

    @app.post("/api/refresh")
    async def refresh(request: Request) -> dict:
        user(request)
        store.set_meta("refresh", "1")
        return {"ok": True}

    async def _json(request: Request) -> dict:
        try:
            data = await request.json()
        except ValueError as e:
            raise ClaimError("Не удалось прочитать данные") from e
        if not isinstance(data, dict):
            raise ClaimError("Не удалось прочитать данные")
        return data

    # --- программа с Windows-сервера ---
    @app.get("/api/sync/queue")
    async def sync_queue(request: Request, live: int = 0) -> dict:
        program(request)
        store.set_meta("program_seen", datetime.now(UTC).isoformat(timespec="seconds"))
        store.set_meta("live", "1" if live else "0")
        return {"claims": store.queue(), "refresh": store.meta("refresh") == "1"}

    @app.post("/api/sync/deals")
    async def sync_deals(request: Request) -> dict:
        program(request)
        store.sync_deals((await _json(request))["shipments"])
        store.set_meta("refresh", "0")
        store.set_meta("deals_synced", datetime.now(UTC).isoformat(timespec="seconds"))
        await run_in_threadpool(store.cleanup)
        return {"ok": True}

    @app.post("/api/sync/result")
    async def sync_result(request: Request) -> dict:
        program(request)
        d = await _json(request)
        store.set_result(int(d["deal_id"]), str(d["state"]), str(d.get("error") or ""), d.get("portal_id"))
        return {"ok": True}

    @app.get("/api/sync/photos/{photo_id}")
    async def sync_photo(request: Request, photo_id: str) -> FileResponse:
        program(request)
        return _photo(photo_id, "no-store")

    return app
