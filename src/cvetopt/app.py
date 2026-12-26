from __future__ import annotations

import asyncio
import os
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path

import uvicorn
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from loguru import logger

from cvetopt.claims import worker as claims_worker
from cvetopt.core import day_log, run_history, vpn_tunnel
from cvetopt.core.job_chains import run_balance_auto_and_delmir
from cvetopt.core.job_manager import job_manager
from cvetopt.core.job_messages import log_file_hint
from cvetopt.core.models import JobStatus
from cvetopt.core.logging_setup import active_log_dir, configure_logging
from cvetopt.core.runtime_settings import (
    RuntimeSettings,
    load_runtime_settings,
    save_runtime_settings,
    validate_biflorica_archive_dir,
    validate_biflorica_download_dir,
    validate_auto_new_workbook_path,
    validate_ecuador_archive_dir,
    validate_ecuador_paths,
    validate_holland_translate_paths,
    validate_mail_output_dirs,
    validate_mail_archive_dir,
)
from cvetopt.core.settings import EnvSettings, SelectionOverride
from cvetopt.core.testing_reset import reset_testing_state
from cvetopt.scrapers.auto1_pipeline import run_auto1_pipeline_job
from cvetopt.scrapers.ecuador_create_job import run_ecuador_create_job
from cvetopt.scrapers.holland_full_cycle import run_holland_full_cycle_job
from cvetopt.scrapers.holland_translate import run_holland_translate_job
from cvetopt.scrapers.holland_translated import run_holland_translated_job
from cvetopt.scrapers.sklad_template_copy import run_sklad_template_copy_job
from cvetopt.scrapers.gypsophila_split import run_gypsophila_split_job
from cvetopt.scrapers.mix_separation import run_mix_separation_job
from cvetopt.scrapers.biflorica import run_biflorica_job
from cvetopt.scrapers.delmir import run_delmir_transport_job
from cvetopt.scrapers.mail_attachments import run_mail_attachments_job
from cvetopt.scrapers.selfcheck_job import run_selfcheck_job
from cvetopt.selfcheck.runner import load_last_result
from cvetopt.statements.job import run_statements_job, statements_status

PROJECT_ROOT = Path(__file__).resolve().parents[2]
RESTART_EXIT_CODE = 42  # лаунчер cvetopt.bat подхватывает этот код и делает git pull + перезапуск.

_TEMPLATES = Jinja2Templates(
    directory=str(Path(__file__).resolve().parent / "ui" / "templates"),
)

app = FastAPI(title="cvetopt", version="0.1.0")
configure_logging(EnvSettings())
job_manager.add_finish_listener(
    lambda job: day_log.record_finished_run(EnvSettings().project_root, job)
)


@app.on_event("startup")
async def _start_scheduler() -> None:
    from cvetopt.core.scheduler import start_scheduler

    asyncio.create_task(start_scheduler())
    asyncio.create_task(_backfill_run_history())
    asyncio.create_task(claims_worker.start_worker())


async def _backfill_run_history() -> None:
    """Прогоны из data/logs → журнал дней, чтобы календарь не начинался с дня обновления."""
    try:
        added = await asyncio.to_thread(
            run_history.backfill_from_logs, EnvSettings().project_root, active_log_dir()
        )
    except Exception:
        logger.exception("Не удалось восстановить историю прогонов из журналов")
        return
    if added:
        logger.info("История прогонов: восстановлено из журналов {}", added)


def _git_version() -> dict[str, str]:
    """Возвращает (commit, date, branch) текущего worktree, или пустые поля если git недоступен."""
    info: dict[str, str] = {"commit": "", "date": "", "branch": ""}
    if not (PROJECT_ROOT / ".git").exists():
        return info
    try:
        info["commit"] = subprocess.check_output(
            ["git", "rev-parse", "--short", "HEAD"], cwd=PROJECT_ROOT, text=True
        ).strip()
    except Exception:
        pass
    try:
        info["date"] = subprocess.check_output(
            ["git", "log", "-1", "--format=%cd", "--date=short"], cwd=PROJECT_ROOT, text=True
        ).strip()
    except Exception:
        pass
    try:
        info["branch"] = subprocess.check_output(
            ["git", "rev-parse", "--abbrev-ref", "HEAD"], cwd=PROJECT_ROOT, text=True
        ).strip()
    except Exception:
        pass
    return info


@app.get("/", response_class=HTMLResponse)
async def index(request: Request) -> HTMLResponse:
    env = EnvSettings()
    runtime_settings = load_runtime_settings(env)
    return _TEMPLATES.TemplateResponse(
        request,
        "index.html",
        {
            "version": _git_version(),
            "git_available": (PROJECT_ROOT / ".git").exists(),
            "runtime_settings": runtime_settings.model_dump(),
            "schedule": _schedule_labels(env),
            "vpn_auto": vpn_tunnel.configured(env),
            "claims_enabled": env.yaml_config().claims.enabled,
        },
    )


_WEEKDAY_SHORT = {
    "monday": "пн", "tuesday": "вт", "wednesday": "ср", "thursday": "чт",
    "friday": "пт", "saturday": "сб", "sunday": "вс",
}


def _schedule_labels(env: EnvSettings) -> dict[str, str]:
    """«вт 09:00» для автозапусков или пустая строка, если выключен."""
    sched = env.yaml_config().schedule

    def _label(task) -> str:
        if not sched.enabled or not task.enabled:
            return ""
        return f"{_WEEKDAY_SHORT[task.weekday]} {task.hour:02d}:{task.minute:02d}"

    st = sched.statements
    statements = (f"каждый день {st.hour:02d}:{st.minute:02d}"
                  if sched.enabled and st.enabled and env.yaml_config().statements.enabled else "")
    return {"biflorica": _label(sched.biflorica), "weekly_chain": _label(sched.weekly_chain),
            "statements": statements}


@app.get("/api/claims")
async def api_claims() -> JSONResponse:
    return JSONResponse(claims_worker.status(EnvSettings()))


@app.get("/api/site-users")
async def api_site_users() -> JSONResponse:
    code, data = await claims_worker.site_users(EnvSettings())
    return JSONResponse(data, status_code=code)


@app.post("/api/site-users")
@app.post("/api/site-users/{user_id}")
async def api_site_users_change(request: Request, user_id: int | None = None) -> JSONResponse:
    # Только JSON: чужая страница в браузере такой запрос без разрешения не отправит.
    if request.headers.get("content-type", "").split(";")[0] != "application/json":
        return JSONResponse({"error": "Нужен JSON"}, status_code=415)
    path = "" if user_id is None else f"/{user_id}"
    code, data = await claims_worker.site_users(EnvSettings(), path, await request.json())
    return JSONResponse(data, status_code=code)


@app.get("/api/today")
async def api_today() -> JSONResponse:
    """Сегодняшние прогоны по кнопкам и отметки шагов — для вкладки «Запуск».

    Завершённые прогоны берутся из журнала дня (переживает перезапуск), идущие — из памяти.
    """
    root = EnvSettings().project_root
    today = datetime.now().date()
    by_id = {r["id"]: r for r in day_log.load_runs(root, today)}
    for job in job_manager.list_recent(500):
        entry = day_log.run_entry(job)
        if entry["started"].startswith(today.isoformat()):
            by_id[job.id] = entry
    runs: dict[str, list[dict]] = {}
    for entry in sorted(by_id.values(), key=lambda r: r["started"]):
        # Страница прогона живёт в памяти: после перезапуска ссылку не показываем.
        entry["has_page"] = job_manager.get(entry["id"]) is not None
        runs.setdefault(entry["kind"], []).append(entry)
    return JSONResponse({
        "runs": runs,
        "marks": day_log.load_marks(root, today),
        "last": run_history.last_runs(root, today),
    })


_HISTORY_WEEKS = 5


@app.get("/api/history")
async def api_history() -> JSONResponse:
    """Вкладка «Журнал»: прогоны по дням за 5 недель (с понедельника) и сводка автозапусков."""
    env = EnvSettings()
    root = env.project_root
    now = datetime.now()
    today = now.date()
    first = today - timedelta(days=today.weekday() + 7 * (_HISTORY_WEEKS - 1))
    days = run_history.history(root, first, today)
    for job in job_manager.list_recent(500):
        entry = day_log.run_entry(job)
        if entry["started"][:10] < first.isoformat():
            continue
        day_runs = days.setdefault(entry["started"][:10], [])
        day_runs[:] = [r for r in day_runs if r["id"] != job.id] + [entry]
    for day_runs in days.values():
        day_runs.sort(key=lambda r: r["started"])
        for entry in day_runs:
            entry["has_page"] = job_manager.get(entry["id"]) is not None
    return JSONResponse({
        "today": today.isoformat(),
        "first": first.isoformat(),
        "days": days,
        "labels": run_history.KIND_LABELS,
        "autoruns": run_history.autorun_overview(root, env.yaml_config().schedule, now, first),
    })


@app.post("/api/steps/{step_id}")
async def api_step_mark(step_id: str, request: Request) -> JSONResponse:
    """Отметка шага: {"state": "done"} — сделан вручную, "undone" — снять, null — убрать отметку."""
    body = await request.json()
    try:
        marks = day_log.set_mark(EnvSettings().project_root, step_id, body.get("state"))
    except ValueError as e:
        return JSONResponse({"error": str(e)}, status_code=400)
    return JSONResponse({"marks": marks})


@app.get("/api/version")
async def api_version() -> JSONResponse:
    return JSONResponse({**_git_version(), "active_job": job_manager.has_active_job()})


@app.get("/api/state")
async def api_state() -> JSONResponse:
    return JSONResponse(
        {
            "active_job": job_manager.has_active_job(),
            "active_job_id": job_manager.active_job_id(),
            "recent": [
                {"id": j.id, "portal_id": j.portal_id, "status": j.status.value}
                for j in job_manager.list_recent(5)
            ],
        }
    )


@app.get("/api/runtime-settings")
async def api_runtime_settings() -> JSONResponse:
    env = EnvSettings()
    return JSONResponse(load_runtime_settings(env).model_dump())


@app.post("/api/runtime-settings")
async def api_runtime_settings_update(request: Request) -> JSONResponse:
    env = EnvSettings()
    try:
        data = await request.json()
        current = load_runtime_settings(env).model_dump()
        if not isinstance(data, dict):
            return JSONResponse({"error": "Ожидался JSON-объект."}, status_code=422)
        merged = {**current, **data}
        try:
            settings = RuntimeSettings.model_validate(merged)
        except Exception as e:
            return JSONResponse({"error": f"Некорректные значения: {e}"}, status_code=422)

        if settings.biflorica_min_age_days < 0 or settings.biflorica_max_age_days < 0:
            return JSONResponse({"error": "Biflorica: период не может быть отрицательным."}, status_code=422)
        if settings.biflorica_min_age_days > settings.biflorica_max_age_days:
            return JSONResponse({"error": "Biflorica: min не может быть больше max."}, status_code=422)
        if settings.biflorica_max_age_days > 365:
            return JSONResponse({"error": "Biflorica: максимум 365 дней."}, status_code=422)
        if settings.delmir_lookback_days < 1 or settings.delmir_lookback_days > 365:
            return JSONResponse({"error": "del-mir: диапазон 1..365 дней."}, status_code=422)
        if settings.mail_lookback_days < 1 or settings.mail_lookback_days > 365:
            return JSONResponse({"error": "Почта: диапазон 1..365 дней."}, status_code=422)
        dir_err = validate_biflorica_download_dir(env, settings.biflorica_download_dir)
        if dir_err:
            return JSONResponse({"error": dir_err}, status_code=422)
        arch_err = validate_biflorica_archive_dir(
            env,
            settings.biflorica_archive_dir,
            settings.biflorica_download_dir,
            runtime=settings,
        )
        if arch_err:
            return JSONResponse({"error": arch_err}, status_code=422)
        auto_err = validate_auto_new_workbook_path(env, settings.auto_new_workbook_path)
        if auto_err:
            return JSONResponse({"error": auto_err}, status_code=422)
        holland_err = validate_holland_translate_paths(
            env,
            settings.holland_dictionary_path,
            settings.holland_sklad_output_dir,
        )
        if holland_err:
            return JSONResponse({"error": holland_err}, status_code=422)
        ecu_err = validate_ecuador_paths(
            env,
            settings.ecuador_template_path,
            settings.ecuador_output_dir,
        )
        if ecu_err:
            return JSONResponse({"error": ecu_err}, status_code=422)
        ecu_arch_err = validate_ecuador_archive_dir(
            env,
            settings.ecuador_archive_dir,
            settings.ecuador_output_dir,
            runtime=settings,
        )
        if ecu_arch_err:
            return JSONResponse({"error": ecu_arch_err}, status_code=422)
        mail_err = validate_mail_output_dirs(env, settings)
        if mail_err:
            return JSONResponse({"error": mail_err}, status_code=422)
        mail_arch_err = validate_mail_archive_dir(
            env,
            settings,
            raw_archive_dir=settings.mail_archive_dir,
        )
        if mail_arch_err:
            return JSONResponse({"error": mail_arch_err}, status_code=422)

        save_runtime_settings(env, settings)
        return JSONResponse({"ok": True, "settings": settings.model_dump()})
    except Exception as e:
        return JSONResponse(
            {"error": f"Ошибка сохранения настроек: {e}"},
            status_code=500,
        )


def _tk_dialog_root():
    import tkinter as tk

    root = tk.Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except tk.TclError:
        pass
    return root


def _pick_folder_native() -> str | None:
    try:
        from tkinter import filedialog
    except ImportError:
        return None
    root = _tk_dialog_root()
    try:
        return filedialog.askdirectory() or None
    finally:
        root.destroy()


def _pick_file_native() -> str | None:
    try:
        from tkinter import filedialog
    except ImportError:
        return None
    root = _tk_dialog_root()
    try:
        return (
            filedialog.askopenfilename(
                title="Выберите Auto_new.xls",
                filetypes=[
                    ("Книга Excel (.xls)", "*.xls"),
                    ("Excel", "*.xls *.xlsx *.xlsm"),
                    ("Все файлы", "*.*"),
                ],
            )
            or None
        )
    finally:
        root.destroy()


@app.post("/api/pick-folder")
async def api_pick_folder() -> JSONResponse:
    """Системный диалог выбора папки (tkinter), только для локального UI."""
    path = await asyncio.to_thread(_pick_folder_native)
    if path is None:
        return JSONResponse(
            {"error": "Диалог недоступен или папка не выбрана. Введите путь вручную."},
            status_code=503,
        )
    return JSONResponse({"path": path})


@app.post("/api/pick-file")
async def api_pick_file() -> JSONResponse:
    """Системный диалог выбора файла (tkinter), только для локального UI."""
    path = await asyncio.to_thread(_pick_file_native)
    if path is None:
        return JSONResponse(
            {"error": "Диалог недоступен или файл не выбран. Введите путь вручную."},
            status_code=503,
        )
    return JSONResponse({"path": path})


@app.post("/api/testing/reset")
async def api_testing_reset(request: Request) -> JSONResponse:
    """Сброс реестров (и опционально файлов) для повторного тестового скачивания."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    try:
        data = await request.json()
    except Exception:
        data = {}
    if not isinstance(data, dict):
        data = {}

    lines = reset_testing_state(
        EnvSettings(),
        biflorica_registry=bool(data.get("biflorica_registry", True)),
        mail_registry=bool(data.get("mail_registry", True)),
        biflorica_files=bool(data.get("biflorica_files", False)),
        mail_files=bool(data.get("mail_files", False)),
    )
    return JSONResponse({"ok": True, "messages": lines})


def _reject_if_busy() -> JSONResponse | None:
    if job_manager.has_active_job():
        return JSONResponse(
            {"error": "Уже выполняется другой прогон. Дождитесь его завершения."},
            status_code=409,
        )
    return None


@app.post("/run/balance-auto")
async def run_balance_auto(
    request: Request,
    delmir_lookback_days: int | None = None,
):
    """
    Объединённый шаг 2+3: сначала balance_auto (Biflorica → перелёты),
    затем delmir_transport (Транспорт трак). del-mir стартует ТОЛЬКО при успехе balance_auto.
    """
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    runtime_settings = load_runtime_settings(env)
    effective_delmir_lookback = (
        delmir_lookback_days
        if delmir_lookback_days is not None
        else runtime_settings.delmir_lookback_days
    )
    if effective_delmir_lookback < 1 or effective_delmir_lookback > 365:
        return JSONResponse(
            {"error": "Период del-mir должен быть в диапазоне 1..365 дней."},
            status_code=422,
        )
    job = job_manager.create_job(f"balance_auto+delmir:{effective_delmir_lookback}d")
    job_manager.schedule(
        job.id,
        run_balance_auto_and_delmir(job.id, env, effective_delmir_lookback),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/holland-full-cycle")
async def run_holland_full_cycle_route(
    request: Request,
    lookback_days: int | None = None,
):
    """Почта → auto1 → перевод (одна цепочка для Голландии)."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    runtime_settings = load_runtime_settings(env)
    effective_lookback = (
        lookback_days if lookback_days is not None else runtime_settings.mail_lookback_days
    )
    if effective_lookback < 1 or effective_lookback > 365:
        return JSONResponse(
            {"error": "Период почты должен быть в диапазоне 1..365 дней."},
            status_code=422,
        )
    job = job_manager.create_job(f"holland_full_cycle:{effective_lookback}d")
    job_manager.schedule(
        job.id,
        run_holland_full_cycle_job(
            job.id,
            env,
            mail_lookback_days_override=effective_lookback,
        ),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/auto1-pipeline")
async def run_auto1_pipeline_route(request: Request):
    """Лист auto1: Scan → Import → Calculate → Sort → for sklad (VBA через Excel, только Windows)."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("auto1_pipeline")
    job_manager.schedule(job.id, run_auto1_pipeline_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/ecuador-create")
async def run_ecuador_create_route(request: Request):
    """BiFlorica xlsx → «Эквадор …xlsm» через шаблон и макрос «Создать файл» (Windows + Excel)."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("ecuador_create")
    job_manager.schedule(job.id, run_ecuador_create_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/holland-translate")
async def run_holland_translate_route(request: Request):
    """Перевод Description в Голландия_1_*.xlsx по Словарь.xls (отдельная кнопка)."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("holland_translate")
    job_manager.schedule(job.id, run_holland_translate_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/holland-translated")
async def run_holland_translated_route(request: Request):
    """После ручного словаря: перевод папок 1+2, ростовка роз, Auto1 до Sort."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("holland_translated")
    job_manager.schedule(job.id, run_holland_translated_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/sklad-template-copy")
async def run_sklad_template_copy_route(request: Request):
    """Копия «шаблон» → «шаблон ДД.ММ.ГГГГ» в папке Инвойсы склад."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("sklad_template_copy")
    job_manager.schedule(job.id, run_sklad_template_copy_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/gypsophila-split")
async def run_gypsophila_split_route(request: Request):
    """Biflorica → «… Гипсофила.xlsx» и «… Роза.xlsx» (аналог макроса Гипсофила + Да)."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("gypsophila_split")
    job_manager.schedule(job.id, run_gypsophila_split_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/mix-separation")
async def run_mix_separation_route(request: Request):
    """Заполненный шаблон склада + Biflorica Mix (любая длина из шаблона) → отдельные позиции."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("mix_separation")
    job_manager.schedule(job.id, run_mix_separation_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/selfcheck")
async def run_selfcheck_route(request: Request):
    """Проверить программу: окружение (только чтение) + логика на тестовых файлах."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    job = job_manager.create_job("selfcheck")
    job_manager.schedule(job.id, run_selfcheck_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/delmir-check")
async def run_delmir_check(request: Request):
    """Проверить del-mir: VPN, вход и чтение данных как в боевом прогоне, без записи в Auto_new.xls."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    lookback_days = load_runtime_settings(env).delmir_lookback_days
    job = job_manager.create_job(f"delmir_check:{lookback_days}d")
    job_manager.schedule(
        job.id,
        run_delmir_transport_job(job.id, env, lookback_days_override=lookback_days, dry_run=True),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.get("/api/selfcheck/last")
async def api_selfcheck_last() -> JSONResponse:
    return JSONResponse(load_last_result(EnvSettings()) or {})


@app.post("/run/biflorica")
async def run_biflorica(
    request: Request,
    min_age_days: int | None = None,
    max_age_days: int | None = None,
):
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    runtime_settings = load_runtime_settings(env)
    effective_min_age = (
        min_age_days if min_age_days is not None else runtime_settings.biflorica_min_age_days
    )
    effective_max_age = (
        max_age_days if max_age_days is not None else runtime_settings.biflorica_max_age_days
    )
    if effective_min_age < 0 or effective_max_age < 0:
        return JSONResponse(
            {"error": "Период Biflorica не может быть отрицательным."},
            status_code=422,
        )
    if effective_min_age > effective_max_age:
        return JSONResponse(
            {"error": "Для Biflorica min_age_days не может быть больше max_age_days."},
            status_code=422,
        )
    if effective_max_age > 365:
        return JSONResponse(
            {"error": "Период Biflorica должен быть в диапазоне 0..365 дней."},
            status_code=422,
        )
    bif_selection = SelectionOverride(
        min_age_days=effective_min_age,
        max_age_days=effective_max_age,
    )
    job = job_manager.create_job(f"biflorica:{effective_min_age}-{effective_max_age}d")

    job_manager.schedule(
        job.id,
        run_biflorica_job(job.id, env, selection_override=bif_selection),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.get("/api/statements/status")
async def api_statements_status() -> JSONResponse:
    """Выписки: последняя выписка по организациям, пропуски, «Не разобрано» за месяц."""
    return JSONResponse(await asyncio.to_thread(statements_status, EnvSettings()))


@app.post("/run/statements")
async def run_statements_route(request: Request, month: str | None = None, path: str | None = None):
    """Выписки Альфа-Банка. Без параметров — забрать письма из почты;
    month=ГГГГ-ММ — пересобрать месячный файл из базы; path — разобрать файл с диска."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    if month:
        try:
            y, m = (int(x) for x in month.split("-"))
            if not 1 <= m <= 12:
                raise ValueError
        except ValueError:
            return JSONResponse({"error": "Месяц в формате ГГГГ-ММ"}, status_code=422)
        job = job_manager.create_job(f"statements:month:{month}")
        job_manager.schedule(job.id, run_statements_job(job.id, env, fetch_mail=False, month=(y, m)))
    elif path:
        file = Path(path.strip().strip('"'))
        if not file.is_file() or file.suffix.lower() not in (".csv", ".zip"):
            return JSONResponse({"error": f"Нет файла .csv/.zip: {file}"}, status_code=422)
        job = job_manager.create_job("statements:file")
        job_manager.schedule(job.id, run_statements_job(job.id, env, fetch_mail=False, files=[file]))
    else:
        job = job_manager.create_job("statements")
        job_manager.schedule(job.id, run_statements_job(job.id, env))
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/mail-attachments")
async def run_mail_attachments(
    request: Request,
    lookback_days: int | None = None,
):
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    env = EnvSettings()
    runtime_settings = load_runtime_settings(env)
    effective_lookback = (
        lookback_days if lookback_days is not None else runtime_settings.mail_lookback_days
    )
    if effective_lookback < 1 or effective_lookback > 365:
        return JSONResponse(
            {"error": "Период должен быть в диапазоне 1..365 дней."},
            status_code=422,
        )
    job = job_manager.create_job(f"mail_attachments:{effective_lookback}d")

    job_manager.schedule(
        job.id,
        run_mail_attachments_job(
            job.id,
            env,
            lookback_days_override=effective_lookback,
        ),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/run/delmir-transport")
async def run_delmir(
    request: Request,
    lookback_days: int = 14,
):
    """Оставлено для отладки — кнопки в UI больше нет, см. /run/balance-auto."""
    busy = _reject_if_busy()
    if busy is not None:
        return busy
    if lookback_days < 1 or lookback_days > 365:
        return JSONResponse(
            {"error": "Период del-mir должен быть в диапазоне 1..365 дней."},
            status_code=422,
        )
    env = EnvSettings()
    job = job_manager.create_job(f"delmir_transport:{lookback_days}d")

    job_manager.schedule(
        job.id,
        run_delmir_transport_job(job.id, env, lookback_days_override=lookback_days),
    )
    return RedirectResponse(url=f"/job/{job.id}", status_code=303)


@app.post("/admin/update")
async def admin_update():
    """
    Сигналит лаунчеру cvetopt.bat выйти с кодом 42 → лаунчер делает git pull + uv sync
    и поднимает сервер снова. На запросе мы успеваем отдать 202, а уже потом грохаемся.
    """
    if job_manager.has_active_job():
        return JSONResponse(
            {"error": "Сейчас выполняется прогон — обновление отложено. Подождите окончания."},
            status_code=409,
        )

    async def _kill_self() -> None:
        await asyncio.sleep(1.0)
        os._exit(RESTART_EXIT_CODE)

    asyncio.create_task(_kill_self())
    return JSONResponse(
        {
            "ok": True,
            "message": "Обновление запущено. Сервер перезапустится через несколько секунд.",
        },
        status_code=202,
    )


@app.get("/job/{job_id}", response_class=HTMLResponse)
async def job_page(request: Request, job_id: str) -> HTMLResponse:
    return _TEMPLATES.TemplateResponse(
        request,
        "job.html",
        {"job_id": job_id, "log_file": log_file_hint()},
    )


@app.get("/api/job/{job_id}")
async def job_api(job_id: str) -> JSONResponse:
    job = job_manager.get(job_id)
    if not job:
        return JSONResponse({"error": "not found"}, status_code=404)
    return JSONResponse(
        {
            "id": job.id,
            "portal_id": job.portal_id,
            "status": job.status.value,
            "logs": job.logs,
            "downloaded_paths": job.downloaded_paths,
            "checks": job.checks,
            "error": job.error,
            "cancellable": job.status in (JobStatus.pending, JobStatus.running),
        }
    )


@app.post("/api/job/{job_id}/cancel")
async def job_cancel(job_id: str) -> JSONResponse:
    ok, message = await job_manager.cancel_job(job_id)
    if not ok:
        status = 404 if message == "Прогон не найден." else 409
        return JSONResponse({"error": message}, status_code=status)
    return JSONResponse({"ok": True, "status": JobStatus.cancelled.value})


def main() -> None:
    env = EnvSettings()
    uvicorn.run(
        "cvetopt.app:app",
        host=env.app_host,
        port=env.app_port,
        reload=False,
    )


if __name__ == "__main__":
    main()
