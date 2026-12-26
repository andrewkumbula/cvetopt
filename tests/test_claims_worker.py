"""Фоновая связь с сайтом не мешает основной работе программы."""

import asyncio
import subprocess
import sys
import unittest
from types import SimpleNamespace
from unittest import mock

from cvetopt.claims import worker


def _env(url: str = "https://example.ru", token: str = "t" * 32):
    cfg = SimpleNamespace(enabled=True, live=False, poll_seconds=0.01, sync_minutes=120, days=25)
    return SimpleNamespace(
        claims_site_url=url, claims_sync_token=token, yaml_config=lambda: SimpleNamespace(claims=cfg)
    )


class WorkerTest(unittest.TestCase):
    def test_without_env_does_nothing(self) -> None:
        run = mock.AsyncMock()
        with mock.patch.object(worker, "EnvSettings", lambda: _env("", "")), mock.patch.object(worker, "run_once", run):
            asyncio.run(asyncio.wait_for(worker.start_worker(), 2))
        run.assert_not_called()

    def test_waits_for_running_job(self) -> None:
        run = mock.AsyncMock()

        async def go() -> None:
            active = mock.Mock(return_value=True)
            with (
                mock.patch.object(worker, "EnvSettings", _env),
                mock.patch.object(worker, "run_once", run),
                mock.patch.object(worker.job_manager, "has_active_job", active),
            ):
                task = asyncio.create_task(worker.start_worker())
                await asyncio.sleep(0.1)
                run.assert_not_called()
                active.return_value = False
                await asyncio.sleep(0.1)
                task.cancel()
                run.assert_called()

        asyncio.run(go())

    def test_app_starts_without_pypdf(self) -> None:
        code = "import sys; sys.modules['pypdf'] = None; import cvetopt.app"
        subprocess.run([sys.executable, "-c", code], check=True, timeout=60, capture_output=True)


if __name__ == "__main__":
    unittest.main()
