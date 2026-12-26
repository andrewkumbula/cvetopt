"""Фоновая связь программы с сайтом рекламаций: туда — сделки, обратно — готовые рекламации.

Идёт мимо job_manager: иначе отправка заняла бы единственный слот и автозапуск вт/чт пропал бы.
"""

from __future__ import annotations

import asyncio
import json
import shutil
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urlparse

from loguru import logger
from playwright.async_api import Page, async_playwright

from cvetopt.claims.portal import (
    ClaimJob, PortalError, confirm_sent, fetch_shipments, load_cache, submit_claim,
)
from cvetopt.core.job_manager import job_manager
from cvetopt.core.settings import EnvSettings, merged_playwright
from cvetopt.scrapers.biflorica_route import open_biflorica

_status: dict[str, str] = {"last_ok": "", "error": ""}


class Site:
    def __init__(self, url: str, token: str) -> None:
        if urlparse(url).scheme != "https" and urlparse(url).hostname not in ("127.0.0.1", "localhost"):
            raise ValueError("Адрес сайта рекламаций должен быть https://")
        self._url, self._token = url.rstrip("/"), token

    def _call(self, path: str, body: dict | None) -> bytes:
        req = urllib.request.Request(
            self._url + path,
            data=None if body is None else json.dumps(body).encode(),
            headers={"Authorization": f"Bearer {self._token}", "Content-Type": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            return resp.read()

    async def get(self, path: str) -> dict:
        return json.loads(await asyncio.to_thread(self._call, path, None))

    async def post(self, path: str, body: dict) -> dict:
        return json.loads(await asyncio.to_thread(self._call, path, body))

    async def file(self, path: str) -> bytes:
        return await asyncio.to_thread(self._call, path, None)

    async def result(self, deal_id: int, state: str, error: str = "", portal_id: int | None = None) -> None:
        await self.post("/api/sync/result", {"deal_id": deal_id, "state": state, "error": error, "portal_id": portal_id})


async def _log(msg: str) -> None:
    logger.info("{}", msg)


async def ensure_login(page: Page, env: EnvSettings, portal, session: Path) -> None:
    password = page.locator(portal.selectors.password).first
    try:
        await password.wait_for(state="visible", timeout=10_000)
    except Exception:
        return
    await page.locator(portal.selectors.email).first.fill(env.biflorica_email)
    await password.fill(env.biflorica_password)
    async with page.expect_navigation(wait_until="domcontentloaded"):
        await page.locator(portal.selectors.login_submit).first.click()
    if await page.locator(portal.selectors.password).first.is_visible():
        raise PortalError("Biflorica не пустила: проверьте логин и пароль")
    session.parent.mkdir(parents=True, exist_ok=True)
    await page.context.storage_state(path=str(session))


async def _send_one(page: Page, base: str, site: Site, item: dict, work: Path, *, live: bool) -> None:
    deal_id = int(item["deal_id"])
    folder = work / "files" / str(deal_id)
    attempted = item["state"] == "sending"
    try:
        if attempted:
            # Прошлую попытку прервали после нажатия «Отправить»: повторять нельзя, только спросить портал.
            res = await confirm_sent(page, base, deal_id, tries=2)
        else:
            shutil.rmtree(folder, ignore_errors=True)
            folder.mkdir(parents=True)
            files = []
            for n, p in enumerate(item["photos"], 1):
                # Имя файла — своё: данным с сайта путь не доверяем.
                path = folder / f"photo_{n:02d}.{'png' if p['ext'] == 'png' else 'jpg'}"
                path.write_bytes(await site.file(f"/api/sync/photos/{p['id']}"))
                files.append(path)
            job = ClaimJob(
                deal_id=deal_id, order_id=int(item["order_id"]), plant=item["plant"], sort=item["sort"],
                qty={str(k): int(v) for k, v in item["qty"].items()}, reason_id=int(item["reason_id"]),
                comment=item["comment"], files=files,
            )

            async def mark() -> None:
                nonlocal attempted
                if live:
                    await site.result(deal_id, "sending")
                    attempted = True

            shot = work / "shots" / f"{deal_id}_{datetime.now():%Y%m%d_%H%M%S}.png"
            res = await submit_claim(page, base, job, live=live, shot=shot, before_send=mark)
        await site.result(deal_id, res.state, portal_id=res.portal_id)
        await _log(f"Рекламации: сделка {deal_id} — {'отправлена' if res.state == 'sent' else 'проверена без отправки'}")
    except PortalError as e:
        await site.result(deal_id, "error", str(e))
        await _log(f"Рекламации: сделка {deal_id} не отправлена — {e}")
    except Exception as e:
        if attempted:
            raise  # останется «Отправляется»; в следующий раз начнём с проверки на портале
        await site.result(deal_id, "error", f"сбой программы: {str(e).splitlines()[0][:200] if str(e) else type(e).__name__}")
        logger.exception("Рекламации: сделка {}", deal_id)
    finally:
        shutil.rmtree(folder, ignore_errors=True)


async def run_once(env: EnvSettings, *, force_sync: bool = False) -> None:
    yaml_cfg = env.yaml_config()
    cfg = yaml_cfg.claims
    site = Site(env.claims_site_url, env.claims_sync_token)
    work = env.project_root / "data" / "claims"
    queue = await site.get(f"/api/sync/queue?live={int(cfg.live)}")
    synced = work / "last_sync"
    fresh = synced.is_file() and datetime.now().timestamp() - synced.stat().st_mtime < cfg.sync_minutes * 60
    need_sync = force_sync or queue["refresh"] or not fresh
    if not queue["claims"] and not need_sync:
        return

    session = env.project_root / "data" / "sessions" / "biflorica_claims.json"
    pw_cfg = merged_playwright(env, yaml_cfg)
    opts: dict = {"viewport": {"width": 1600, "height": 1000}}
    if session.exists():
        opts["storage_state"] = str(session)
    async with async_playwright() as p, open_biflorica(
        env, yaml_cfg.portals.biflorica, p,
        launch_kwargs={"headless": pw_cfg.headless}, context_opts=opts,
        navigation_timeout_ms=pw_cfg.navigation_timeout_ms, log=_log,
    ) as (page, portal):
        await ensure_login(page, env, portal, session)
        base = "https://" + (urlparse(portal.login_url).hostname or "")
        for item in queue["claims"]:
            await _send_one(page, base, site, item, work, live=cfg.live)
        if need_sync or queue["claims"]:
            cache_path = work / "deals.json"
            cache = load_cache(cache_path)
            shipments = await fetch_shipments(page, base, date.today(), days=cfg.days, cache=cache, log=_log)
            await site.post("/api/sync/deals", {"shipments": shipments})
            keep = {str(d["deal_id"]) for s in shipments for d in s["deals"]}
            work.mkdir(parents=True, exist_ok=True)
            cache_path.write_text(json.dumps({k: v for k, v in cache.items() if k in keep}, ensure_ascii=False), encoding="utf-8")
            synced.touch()
            await _log(f"Рекламации: на сайт отправлено поставок {len(shipments)}, позиций {len(keep)}")


def status(env: EnvSettings) -> dict:
    cfg = env.yaml_config().claims
    return {"enabled": cfg.enabled, "live": cfg.live, "url": env.claims_site_url, **_status}


async def site_users(env: EnvSettings, path: str = "", body: dict | None = None) -> tuple[int, dict]:
    """Сотрудники сайта для вкладки программы: (код, ответ сайта)."""
    if not env.claims_site_url or not env.claims_sync_token:
        return 503, {"error": "В .env не заданы CLAIMS_SITE_URL и CLAIMS_SYNC_TOKEN"}
    try:
        site = Site(env.claims_site_url, env.claims_sync_token)
        path = "/api/sync/users" + path
        return 200, await (site.get(path) if body is None else site.post(path, body))
    except urllib.error.HTTPError as e:
        if e.code == 422:
            return 422, json.loads(e.read())
        reason = "ключ в .env не подходит" if e.code == 401 else f"сайт ответил {e.code}"
        return 502, {"error": f"Не получилось: {reason}"}
    except (OSError, ValueError) as e:
        return 502, {"error": f"Нет связи с сайтом: {e}"}


async def start_worker() -> None:
    env = EnvSettings()
    cfg = env.yaml_config().claims
    if not cfg.enabled:
        return
    if not env.claims_site_url or not env.claims_sync_token:
        _status["error"] = "в .env не заданы CLAIMS_SITE_URL и CLAIMS_SYNC_TOKEN"
        logger.warning("Рекламации: {}", _status["error"])
        return
    logger.info("Рекламации: связь с сайтом включена, отправка {}", "настоящая" if cfg.live else "в режиме проверки")
    pause = cfg.poll_seconds
    while True:
        # Обычный прогон важнее: не открываем второй вход на Biflorica, пока он идёт.
        if job_manager.has_active_job():
            await asyncio.sleep(cfg.poll_seconds)
            continue
        try:
            # Потолок: зависший браузер не должен остановить связь навсегда.
            await asyncio.wait_for(run_once(env), timeout=timedelta(minutes=30).total_seconds())
            _status.update(last_ok=datetime.now().isoformat(timespec="seconds"), error="")
            pause = cfg.poll_seconds
        except Exception as e:
            _status["error"] = (str(e).splitlines() or [""])[0][:200] or type(e).__name__
            logger.warning("Рекламации: {}", _status["error"])
            pause = min(pause * 2, 900)
        await asyncio.sleep(pause)
