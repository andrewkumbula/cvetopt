"""python -m cvetopt.claims serve | add <логин> "Имя" --role admin | reset <id> | on <id> | off <id> | users | sync"""

from __future__ import annotations

import argparse
import asyncio
import os
from pathlib import Path


def main() -> None:
    p = argparse.ArgumentParser(prog="cvetopt.claims")
    p.add_argument("--data", default=os.getenv("CLAIMS_DATA_DIR", "data/claims-site"), help="папка базы и фото")
    p.add_argument("--url", default=os.getenv("CLAIMS_PUBLIC_URL", "http://127.0.0.1:9462"), help="адрес сайта для ссылок")
    sub = p.add_subparsers(dest="cmd", required=True)
    serve = sub.add_parser("serve")
    serve.add_argument("--port", type=int, default=9462)
    add = sub.add_parser("add")
    add.add_argument("login")
    add.add_argument("name")
    add.add_argument("--role", default="warehouse", help="warehouse, shop, senior или admin")
    for name in ("reset", "on", "off"):
        sub.add_parser(name).add_argument("id", type=int)
    sub.add_parser("users")
    sub.add_parser("sync", help="один обмен программы с сайтом")
    a = p.parse_args()

    if a.cmd == "sync":
        from cvetopt.claims.worker import run_once
        from cvetopt.core.settings import EnvSettings

        asyncio.run(run_once(EnvSettings(), force_sync=True))
        return

    data = Path(a.data)
    data.mkdir(parents=True, exist_ok=True)
    if a.cmd == "serve":
        import uvicorn

        from cvetopt.claims.server import create_app

        app = create_app(data, os.getenv("CLAIMS_SYNC_TOKEN", ""), secure_cookie=a.url.startswith("https://"))
        # Ссылки-приглашения не должны попадать в журнал.
        uvicorn.run(app, host="127.0.0.1", port=a.port, access_log=False)
        return

    from cvetopt.claims.store import ROLES, ClaimError, Store

    store = Store(data)
    try:
        if a.cmd == "users":
            for u in store.users():
                print(u["id"], u["login"], u["name"], ROLES[u["role"]][0], "" if u["active"] else "отключён")
        elif a.cmd == "add":
            print("Пароль:", store.add_user(a.login, a.name, a.role)[1])
        elif a.cmd == "reset":
            print("Новый пароль:", store.reset_password(a.id))
        else:
            store.set_active(a.id, a.cmd == "on")
            print("Включён" if a.cmd == "on" else "Отключён")
    except ClaimError as e:
        raise SystemExit(str(e)) from e


if __name__ == "__main__":
    main()
