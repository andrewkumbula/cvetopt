"""Biflorica: список сделок для сайта рекламаций и заполнение окна «Рекламация».

Проверено на портале 26.12.2026: на сделку бывает только одна рекламация,
GET /api/reclamations/create/deal_id/<id> отдаёт её id (0 — ещё нет) и ничего не создаёт.
Поэтому перед отправкой и после неё спрашиваем портал, а не гадаем.
"""

from __future__ import annotations

import asyncio
import html
import json
import re
from collections.abc import Awaitable, Callable
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlparse

from playwright.async_api import Page, Response, Route

LogFn = Callable[[str], Awaitable[None]]

# Эти адреса портала меняют или снимают рекламации; у некоторых метод GET.
_NEVER = ("/reclamations/delete", "/reclamations/withdraw", "/reclamations/removePhoto", "/Deals/cancel")
_OK_JSON = {"query": False, "data": {}, "infoMessage": [], "errors": [], "fieldsErrors": []}
_DRAFT_STATUS = 9
_DIALOG = "#bf-create-reclamation-dialog"


class PortalError(Exception):
    """Не отправлено, причина понятна человеку."""


@dataclass
class ClaimJob:
    deal_id: int
    order_id: int
    plant: str
    sort: str
    qty: dict[str, int]
    reason_id: int
    comment: str
    files: list[Path] = field(default_factory=list)


@dataclass(frozen=True)
class SubmitResult:
    state: str  # sent | dry
    portal_id: int | None = None


async def _get_json(page: Page, base: str, path: str) -> dict:
    resp = await page.context.request.get(base + path, timeout=60_000)
    try:
        data = await resp.json()
    except Exception as e:
        raise PortalError(f"Biflorica ответила не данными (HTTP {resp.status})") from e
    if not resp.ok or data.get("errors"):
        raise PortalError(f"Biflorica вернула ошибку (HTTP {resp.status})")
    return data["data"]


def _plain(value: object) -> str:
    return " ".join(html.unescape(re.sub(r"<[^>]+>", "", str(value or ""))).split()).strip(" ,")


def row_keys(items: list[dict]) -> list[str]:
    """Имя строки окна. Обычно это длина; если в сделке несколько сортов — сорт и длина."""
    sorts = {_plain(i["sort"]) for i in items}
    return [str(i["length"]) if len(sorts) == 1 else f"{_plain(i['sort'])} {i['length']}" for i in items]


def parse_claim_form(item: dict) -> dict:
    """Ответ create/deal_id → плантация, сорт, длины. «ECUAFL-Роза-Explorer-60/70» → ECUAFL."""
    rows = item.get("items") or []
    if not rows:
        raise PortalError("в сделке нет длин")
    typ = _plain(rows[0]["type"])
    sort = " / ".join(dict.fromkeys(_plain(r["sort"]) for r in rows))
    info = _plain(item.get("deal_info"))
    plant = info.split(f"-{typ}-", 1)[0] if f"-{typ}-" in info else info.split("-", 1)[0]
    # Один сорт и длина двумя пачками — две строки в окне; кладовщику показываем одну.
    lengths: dict[str, dict] = {}
    for r, key in zip(rows, row_keys(rows), strict=True):
        item_row = lengths.setdefault(key, {"length": key, "stems": 0, "price": float(r["price"])})
        item_row["stems"] += int(r["stems"])
    return {
        "plant": plant,
        "type": typ,
        "sort": sort,
        "items": list(lengths.values()),
        "portal_claim": int(item.get("id") or 0),
        "portal_status": _plain(item.get("status")),
    }


async def claim_form(page: Page, base: str, deal_id: int) -> dict:
    return (await _get_json(page, base, f"/api/reclamations/create/deal_id/{deal_id}"))["item"]


async def plant_names(page: Page, base: str, log: LogFn) -> dict[str, str]:
    """Номер плантации → полное название. Без справочника работаем дальше: на сайте останутся коды."""
    try:
        names = (await _get_json(page, base, "/api/handbook?language=ru&sections%5B%5D=trademark"))["trademark"]
        return {str(k): _plain(v) for k, v in names.items()}
    except Exception as e:
        await log(f"Рекламации: названия плантаций не получены — {e}")
        return {}


async def fetch_shipments(
    page: Page, base: str, today: date, *, days: int, cache: dict[str, dict], log: LogFn
) -> list[dict]:
    """Поставки, которые уже вылетели, не старше days дней. cache — неизменные данные сделок."""

    async def pages(path: str, params: list[tuple[str, str]]) -> list[dict]:
        rows: list[dict] = []
        for n in range(1, 21):
            data = await _get_json(page, base, f"{path}?{urlencode([*params, ('limit', '50'), ('page', str(n))])}")
            rows += data["list"]
            if len(data["list"]) < 50:
                break
        return rows

    # Заказ создают до вылета — берём с запасом, отбираем по дате вылета.
    start = today - timedelta(days=days + 30)
    orders = await pages(
        "/api/orders",
        [("sort", "created_at"), ("direct", "desc"), ("purpose", "0"), ("show[]", "all"),
         ("startDate", f"{start:%d.%m.%Y}"), ("endDate", f"{today:%d.%m.%Y}")],
    )
    names = await plant_names(page, base, log)
    out = []
    for order in orders:
        try:
            air = datetime.strptime(order["adate"], "%d %b %Y").date()
        except (KeyError, ValueError):
            continue
        if not today - timedelta(days=days) <= air <= today:
            continue
        order_id = int(order["guid"])
        rows = await pages(
            "/api/requests/list",
            [("orders", str(order_id)), ("new_market", "1"), ("order_purpose", "0"), ("show[]", "deals"),
             ("sort", "utime"), ("direct", "desc"), ("startDate", ""), ("endDate", ""), ("deliveryToCargoFilter", "")],
        )
        deals = []
        for row in rows:
            deal_id = int(row.get("buyer_deal_id") or 0)
            claimed = bool(row.get("reclamation_status"))
            if not deal_id or row.get("status_raw") != "deal" or not (row.get("valid_for_reclamation") or claimed):
                continue
            key = str(deal_id)
            info = cache.get(key)
            if info is None or claimed or info["portal_claim"]:
                try:
                    info = parse_claim_form(await claim_form(page, base, deal_id))
                except (PortalError, KeyError, TypeError, ValueError) as e:
                    await log(f"Рекламации: сделка {deal_id} пропущена — {e}")
                    continue
                cache[key] = info
            deals.append({"deal_id": deal_id, "invoice": _plain(row.get("invoice")),
                          "plant_name": names.get(str(row.get("farm")), ""), **info})
        out.append(
            {"order_id": order_id, "name": _plain(order.get("orderName", {}).get("text")), "air_date": air.isoformat(), "deals": deals}
        )
    return out


@dataclass(frozen=True)
class FormRow:
    label: str  # длина на галочке в окне
    take: int  # сколько стеблей заявить в этой строке окна, 0 — не отмечать


def plan_rows(items: list[dict], qty: dict[str, int]) -> list[FormRow]:
    """Раскладывает стебли по строкам окна; у одного сорта и длины строк бывает несколько."""
    left = dict(qty)
    rows = []
    for item, key in zip(items, row_keys(items), strict=True):
        take = min(left.get(key, 0), int(item["stems"]))
        left[key] = left.get(key, 0) - take
        rows.append(FormRow(str(item["length"]), take))
    for length, n in left.items():
        if n > 0:
            raise PortalError(f"{length} см: в сделке {qty[length] - n} стеблей, а в рекламации {qty[length]}")
    return rows


def expected_items(rows: list[FormRow]) -> list[str]:
    """Страница шлёт количества по порядку строк: пропущенные — пустыми, хвост без галочек не шлёт."""
    values = [str(r.take) if r.take else "" for r in rows]
    while values and not values[-1]:
        values.pop()
    return values


def check_payload(job: ClaimJob, rows: list[FormRow], body: str) -> str:
    """Пусто — всё верно, иначе что не совпало."""
    pairs = parse_qsl(body, keep_blank_values=True)
    sent = dict(pairs)
    want = {"id": "0", "deal_id": str(job.deal_id), "reclamation_reason_id": str(job.reason_id)}
    for key, value in want.items():
        if sent.get(key) != value:
            return f"{key}: нужно {value}, в форме {sent.get(key)!r}"
    items = [v for k, v in pairs if k.startswith("items")]
    if items != expected_items(rows):
        return f"стебли: нужно {expected_items(rows)}, в форме {items}"
    files = [k for k in sent if k.startswith("files[")]
    if len(files) != len(job.files):
        return f"файлов в форме {len(files)}, нужно {len(job.files)}"
    if "".join(sent.get("comment", "").split()) != "".join(job.comment.split()):
        return "комментарий не совпал"
    return ""


class ClaimGuard:
    """Стоит между страницей и порталом. Создание пропускает один раз, только для своей сделки
    и только если поля совпали. live=False — не пропускает ничего, отвечает за портал сам."""

    def __init__(self, job: ClaimJob, rows: list[FormRow], *, live: bool) -> None:
        self.job, self.rows, self.live = job, rows, live
        self.armed = False
        self.passed = False
        self.body = ""
        self.problem = ""
        self.refusal = ""

    async def watch(self, response: Response) -> None:
        """Ответ портала на создание: если отказ — запоминаем причину, а не ждём окна «Готово»."""
        if response.request.method != "POST" or "/reclamations/create" not in response.url:
            return
        try:
            data = await response.json()
            if data.get("errors") or data.get("fieldsErrors"):
                self.refusal = json.dumps([data.get("errors"), data.get("fieldsErrors")], ensure_ascii=False)[:200]
        except Exception:
            self.refusal = f"HTTP {response.status}"

    async def handle(self, route: Route) -> None:
        req = route.request
        path = urlparse(req.url).path
        if any(p in path for p in _NEVER):
            await route.abort()
        elif "reclamationsUploads" in path and req.method != "GET":
            if req.method == "POST" and self.live:
                await route.continue_()
            elif req.method == "POST":
                await route.fulfill(json={"success": True})
            else:
                await route.abort()
        elif "/reclamations/create" in path and req.method != "GET":
            await self._create(route, path)
        elif "/reclamations/forConsideration" in path:
            if self.live and self.passed and path.endswith(f"/{self.job.deal_id}"):
                await route.continue_()
            else:
                await route.fulfill(json=_OK_JSON)
        else:
            await route.fallback()

    async def _create(self, route: Route, path: str) -> None:
        self.body = route.request.post_data or ""
        if not self.armed or self.passed or not path.endswith(f"/deal_id/{self.job.deal_id}"):
            self.problem = "неожиданная попытка создать рекламацию"
        else:
            self.problem = check_payload(self.job, self.rows, self.body)
        if self.problem:
            await route.abort()
            return
        self.passed = True
        if self.live:
            await route.continue_()
        else:
            await route.fulfill(json=_OK_JSON)


_ROW_INDEX = """(deal) => {
  const rows = [...document.querySelectorAll('tr[ng-repeat*="request_row"]')];
  return rows.findIndex(r => { const s = angular.element(r).scope(); return s && s.request_row && s.request_row.buyer_deal_id == deal; });
}"""
_UPLOADS = """() => $('#fine-uploader-gallery').fineUploader('getUploads').map(u => u.status)"""


async def submit_claim(
    page: Page, base: str, job: ClaimJob, *, live: bool, shot: Path | None = None,
    before_send: Callable[[], Awaitable[None]] | None = None,
) -> SubmitResult:
    form = await claim_form(page, base, job.deal_id)
    if int(form.get("id") or 0):
        return _existing(form)
    info = parse_claim_form(form)
    if info["plant"] != job.plant or info["sort"] != job.sort:
        raise PortalError(f"по этой сделке на Biflorica другая позиция: {info['plant']}, {info['sort']}")
    rows = plan_rows(form["items"], job.qty)
    if not job.files:
        raise PortalError("нет фото, без них Biflorica рекламацию не примет")

    guard = ClaimGuard(job, rows, live=live)
    await page.route("**/*", guard.handle)
    page.on("response", guard.watch)
    try:
        await _fill_and_send(page, base, job, rows, guard, shot, before_send)
    except PortalError:
        raise
    except Exception as e:
        # После нажатия исход знает только портал.
        if not (live and guard.passed):
            raise PortalError(f"окно рекламации не заполнилось: {str(e).splitlines()[0][:200]}") from e
    finally:
        await page.unroute("**/*", guard.handle)
        page.remove_listener("response", guard.watch)
    if not live:
        return SubmitResult("dry")
    try:
        return await confirm_sent(page, base, job.deal_id)
    except PortalError as e:
        raise PortalError(f"{e} (ответ: {guard.refusal})" if guard.refusal else str(e)) from e


async def confirm_sent(page: Page, base: str, deal_id: int, *, tries: int = 4, pause: float = 5) -> SubmitResult:
    for n in range(tries):
        if n:
            await asyncio.sleep(pause)
        form = await claim_form(page, base, deal_id)
        if int(form.get("id") or 0) and int(form.get("status_id") or 0) != _DRAFT_STATUS:
            return _existing(form)
    if int(form.get("id") or 0):
        return _existing(form)
    raise PortalError("Biflorica рекламацию не создала, можно отправить ещё раз")


def _existing(form: dict) -> SubmitResult:
    if int(form.get("status_id") or 0) == _DRAFT_STATUS:
        raise PortalError(f"рекламация № {form['id']} осталась на Biflorica черновиком, отправьте её там вручную")
    return SubmitResult("sent", int(form["id"]))


async def _fill_and_send(
    page: Page, base: str, job: ClaimJob, rows: list[FormRow], guard: ClaimGuard, shot: Path | None,
    before_send: Callable[[], Awaitable[None]] | None,
) -> None:
    await page.goto(f"{base}/marketPlaceNew/default/requests/order/{job.order_id}", wait_until="domcontentloaded")
    await page.wait_for_selector('tr[ng-repeat*="request_row"]', timeout=60_000)
    index = -1
    for _ in range(20):
        index = await page.evaluate(_ROW_INDEX, job.deal_id)
        if index >= 0:
            break
        await page.wait_for_timeout(500)
    if index < 0:
        raise PortalError("сделка не найдена на странице заказа")
    await page.locator('tr[ng-repeat*="request_row"]').nth(index).locator("button.btn-reclamation-create").click()
    dialog = page.locator(_DIALOG)
    await page.wait_for_selector(f"{_DIALOG}.in", timeout=20_000)
    table = dialog.locator("table.cr-sizes-table")
    await table.locator(f"#priceAdd{len(rows) - 1}").wait_for(state="visible", timeout=20_000)

    for i, row in enumerate(rows):
        label = table.locator(f'label[for="checkPriceAdd{i}"]')
        if (await label.inner_text()).strip() != row.label:
            raise PortalError("длины в окне Biflorica идут не в том порядке")
        if row.take:
            await label.click()  # до галочки поле количества заблокировано
            stems = table.locator(f"#priceAdd{i}")
            await stems.fill(str(row.take))
            await stems.press("End")
    await dialog.locator("#fine-uploader-gallery input[type=file]").set_input_files([str(p) for p in job.files])
    for _ in range(240):
        states = await page.evaluate(_UPLOADS)
        if any(s in ("upload failed", "rejected") for s in states):
            raise PortalError("Biflorica не приняла фото")
        if len(states) == len(job.files) and all(s == "upload successful" for s in states):
            break
        await page.wait_for_timeout(500)
    else:
        raise PortalError("фото не загрузились за 2 минуты")

    select = dialog.locator(".ui-select-container").first
    await select.locator(".ui-select-toggle").click()
    await select.locator(".ui-select-choices-row").nth(job.reason_id - 1).click()
    await dialog.locator('textarea[ng-model="reclamation.edited.comment"]').fill(job.comment)
    await page.wait_for_timeout(800)
    if shot:
        shot.parent.mkdir(parents=True, exist_ok=True)
        await page.screenshot(path=str(shot))
    if before_send:
        await before_send()
    guard.armed = True
    await dialog.get_by_role("button", name="Отправить", exact=True).click()
    for _ in range(120):
        if guard.problem:
            raise PortalError(f"форма заполнилась неверно, не отправлено ({guard.problem})")
        if guard.refusal:
            return  # создалась ли рекламация, скажет confirm_sent
        if guard.passed and await page.locator(".bf-reclamation-info-dialog.in").count():
            await page.wait_for_timeout(2000)  # страница досылает forConsideration
            return
        await page.wait_for_timeout(250)
    if not guard.passed:
        errors = await page.evaluate(
            f"() => JSON.stringify(angular.element(document.querySelector('{_DIALOG}')).scope().reclamation.errors || {{}})"
        )
        raise PortalError(f"Biflorica не приняла форму: {errors[:200]}")


def load_cache(path: Path) -> dict[str, dict]:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
