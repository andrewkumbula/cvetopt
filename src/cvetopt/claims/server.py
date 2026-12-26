"""Сайт ЦветОпт: главная и раздел «Брак». Живёт отдельно от программы: о Biflorica ничего не знает,
сделки присылает и рекламации забирает программа с Windows-сервера (claims/worker.py)."""

from __future__ import annotations

import asyncio
import hmac
import time
from datetime import UTC, datetime
from pathlib import Path
from urllib.parse import parse_qs

from fastapi import FastAPI, HTTPException, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, Response

from cvetopt.claims.store import MAX_PHOTO_BYTES, REASONS, ROLES, ClaimError, Store, rights

COOKIE = "claims_session"
_HOME = Path(__file__).with_name("home.html")
_PAGE = Path(__file__).with_name("page.html")
_LOGIN = """<!DOCTYPE html><html lang="ru"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>ЦветОпт — вход</title><style>body{{font-family:Onest,"Segoe UI",system-ui,sans-serif;max-width:24rem;margin:3rem auto;padding:0 1.25rem;background:#f7f8f6;color:#18211c}}
label{{display:block;font-weight:600;margin:1rem 0 .35rem}}input,button{{font:inherit;width:100%;box-sizing:border-box;padding:.8rem;border-radius:8px;border:1px solid #d9ded9;background:#fff}}
button{{margin-top:1.4rem;border:0;background:#2c6e49;color:#fff;font-weight:600}}:focus-visible{{outline:3px solid #7fb394;outline-offset:2px}}.bad{{background:#fdecea;color:#b42318;border-radius:8px;padding:.65rem .8rem}}</style>
<h1>ЦветОпт</h1>{error}<form method="post" action="/login"><label for="l">Логин</label><input id="l" name="login" autocomplete="username" autocapitalize="none" autocorrect="off" spellcheck="false" required>
<label for="p">Пароль</label><input id="p" name="password" type="password" autocomplete="current-password" required><button>Войти</button></form></html>"""
# Подбор пароля: не больше стольких неудач за окно.
_FAIL_WINDOW = 15 * 60
_FAILS_PER_LOGIN = 10
_FAILS_PER_IP = 50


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
    fails: dict[str, list[float]] = {}
    checking = asyncio.Lock()  # scrypt берёт 16 МБ: проверяем пароли по одному

    def login_page(error: str, code: int) -> HTMLResponse:
        return HTMLResponse(_LOGIN.format(error=f'<p class="bad" role="alert">{error}</p>' if error else ""), code)

    def blocked(keys: dict[str, int]) -> bool:
        since = time.monotonic() - _FAIL_WINDOW
        for key in [k for k, times in fails.items() if times[-1] < since]:
            del fails[key]
        return any(len([t for t in fails.get(k, []) if t >= since]) >= limit for k, limit in keys.items())

    def set_session(response: Response, session: str) -> Response:
        response.set_cookie(COOKIE, session, max_age=400 * 86400, httponly=True, secure=secure_cookie, samesite="lax")
        return response

    @app.post("/login")
    async def login(request: Request) -> Response:
        form = parse_qs((await body_limited(request, 4096)).decode("utf-8", "replace"), keep_blank_values=True)
        name, password = form.get("login", [""])[0][:64], form.get("password", [""])[0]
        ip = request.headers.get("x-real-ip") or (request.client.host if request.client else "")
        keys = {"l:" + name.strip().casefold(): _FAILS_PER_LOGIN, "i:" + ip: _FAILS_PER_IP}
        async with checking:
            if blocked(keys):
                return login_page("Слишком много попыток. Повторить можно через 15 минут.", 429)
            session = await run_in_threadpool(store.login, name, password)
            if session is None:
                for key in keys:
                    fails.setdefault(key, []).append(time.monotonic())
                return login_page("Неверный логин или пароль.", 401)
        fails.pop("l:" + name.strip().casefold(), None)
        return set_session(RedirectResponse("/", 303), session)

    @app.post("/api/logout")
    async def logout(request: Request) -> Response:
        store.logout(request.cookies.get(COOKIE, ""))
        response = JSONResponse({"ok": True})
        response.delete_cookie(COOKIE)
        return response

    @app.post("/api/password")
    async def password(request: Request) -> Response:
        me, data = user(request), await _json(request)
        key = {f"p:{me['id']}": _FAILS_PER_LOGIN}
        async with checking:
            if blocked(key):
                raise ClaimError("Слишком много попыток. Повторить можно через 15 минут.")
            try:
                session = await run_in_threadpool(
                    store.change_password, me["id"], str(data.get("old") or ""), str(data.get("new") or "")
                )
            except ClaimError:
                fails.setdefault(next(iter(key)), []).append(time.monotonic())
                raise
        return set_session(JSONResponse({"ok": True}), session)

    # --- страница и её данные ---
    @app.get("/")
    async def home(request: Request) -> HTMLResponse:
        return _page(request, _HOME)

    @app.get("/brak")
    async def brak(request: Request) -> HTMLResponse:
        return _page(request, _PAGE)

    def _page(request: Request, path: Path) -> HTMLResponse:
        if store.user_by_session(request.cookies.get(COOKIE, "")) is None:
            return login_page("", 401)
        return HTMLResponse(path.read_text(encoding="utf-8"))

    @app.get("/api/state")
    async def state(request: Request) -> dict:
        me = user(request)
        return {
            "me": {"id": me["id"], "name": me["name"], "role": ROLES[me["role"]][0],
                   "send": "send" in rights(me["role"])},
            "reasons": REASONS,
            "shipments": store.shipments(),
            "program_seen": store.meta("program_seen"),
            "deals_synced": store.meta("deals_synced"),
            "live": store.meta("live") == "1",
        }

    @app.get("/api/shipments/{order_id}")
    async def shipment(request: Request, order_id: int) -> dict:
        me = user(request)
        found = store.shipment(order_id)
        if found is None:
            raise HTTPException(404, "Нет такой поставки")
        if "send" not in rights(me["role"]):
            for deal in found["deals"]:
                for item in deal["items"]:
                    del item["price"]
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

    # --- сотрудники: заводит и меняет только основная программа ---
    @app.get("/api/sync/users")
    async def sync_users(request: Request) -> dict:
        program(request)
        return {"roles": {k: v[0] for k, v in ROLES.items()}, "users": store.users()}

    @app.post("/api/sync/users")
    async def sync_add_user(request: Request) -> dict:
        program(request)
        d = await _json(request)
        user_id, new_password = await run_in_threadpool(
            store.add_user, str(d.get("login") or ""), str(d.get("name") or ""), str(d.get("role") or "")
        )
        return {"id": user_id, "password": new_password}

    @app.post("/api/sync/users/{user_id}")
    async def sync_change_user(request: Request, user_id: int) -> dict:
        program(request)
        d = await _json(request)
        if "role" in d:
            store.set_role(user_id, str(d["role"]))
        elif "active" in d:
            store.set_active(user_id, d["active"] is True)
        elif d.get("reset") is True:
            return {"password": await run_in_threadpool(store.reset_password, user_id)}
        else:
            raise ClaimError("Нечего менять")
        return {"ok": True}

    return app
