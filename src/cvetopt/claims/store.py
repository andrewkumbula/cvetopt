"""База сайта рекламаций (SQLite). Одна рекламация Biflorica = одна сделка; записи о браке
от разных людей копятся по сделке и складываются при отправке."""

from __future__ import annotations

import hashlib
import hmac
import json
import re
import secrets
import sqlite3
import threading
from contextlib import contextmanager
from datetime import UTC, date, datetime, timedelta
from pathlib import Path

REASONS = {
    1: "Ломаный цветок",
    2: "Гнилой цветок",
    3: "Отваливаются бутоны",
    4: "Осыпается листва",
    5: "Старый цветок",
    6: "Не отпивается цветок",
    7: "Не хватает стеблей",
    8: "Другое",
}
# Biflorica принимает 20 МБ на рекламацию — оставляем запас.
MAX_DEAL_BYTES = 19 * 1024 * 1024
MAX_PHOTO_BYTES = 8 * 1024 * 1024
MAX_PHOTOS_PER_ENTRY = 20

# Biflorica принимает рекламации 14 дней от вылета (по 167 поданным: позже 14-го дня — ни одной).
CLAIM_DAYS = 14

# queued → sending → sent | error; dry — проверка без отправки (править и отправлять можно).
LOCKED = ("queued", "sending", "sent")
RESULT_STATES = ("sending", "sent", "error", "dry")

_SCHEMA = """
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, name TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1,
  login TEXT NOT NULL DEFAULT '', role TEXT NOT NULL DEFAULT 'warehouse', password TEXT NOT NULL DEFAULT '',
  last_login TEXT NOT NULL DEFAULT '');
CREATE TABLE IF NOT EXISTS tokens(hash TEXT PRIMARY KEY, user_id INTEGER NOT NULL, kind TEXT NOT NULL, created TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS shipments(order_id INTEGER PRIMARY KEY, name TEXT NOT NULL, air_date TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS deals(deal_id INTEGER PRIMARY KEY, order_id INTEGER NOT NULL, plant TEXT NOT NULL, type TEXT NOT NULL,
  sort TEXT NOT NULL, invoice TEXT NOT NULL, items TEXT NOT NULL, portal_claim INTEGER NOT NULL DEFAULT 0,
  portal_status TEXT NOT NULL DEFAULT '', plant_name TEXT NOT NULL DEFAULT '');
CREATE TABLE IF NOT EXISTS entries(id INTEGER PRIMARY KEY, client_id TEXT NOT NULL UNIQUE, deal_id INTEGER NOT NULL,
  qty TEXT NOT NULL, reason_id INTEGER NOT NULL, note TEXT NOT NULL, user_id INTEGER NOT NULL, created TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS photos(id TEXT PRIMARY KEY, entry_id INTEGER, user_id INTEGER NOT NULL, ext TEXT NOT NULL,
  size INTEGER NOT NULL, created TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS claims(deal_id INTEGER PRIMARY KEY, state TEXT NOT NULL, portal_id INTEGER, error TEXT NOT NULL DEFAULT '',
  sent_by INTEGER, updated TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT NOT NULL);
"""


# Роль → подпись и права. Права: claims — отмечать брак, send — отправлять рекламации, видеть суммы и
# удалять чужие записи. Разделы для администратора (суммы, выписки) добавятся сюда же.
ROLES: dict[str, tuple[str, frozenset[str]]] = {
    "warehouse": ("Кладовщик", frozenset({"claims"})),
    "shop": ("Магазин", frozenset({"claims"})),
    "senior": ("Старший", frozenset({"claims", "send"})),
    "admin": ("Администратор", frozenset({"claims", "send"})),
}
_PASSWORD_CHARS = "abcdefghjkmnpqrstuvwxyz23456789"  # без похожих l/1, o/0, i
MIN_PASSWORD = 8


def rights(role: str) -> frozenset[str]:
    return ROLES[role][1] if role in ROLES else frozenset()


def _hash_password(password: str, salt: bytes) -> str:
    return salt.hex() + ":" + hashlib.scrypt(password.encode(), salt=salt, n=2**14, r=8, p=1).hex()


def _password_ok(password: str, stored: str) -> bool:
    # Пустой хеш проверяем так же долго: по времени ответа не узнать, есть ли такой логин.
    salt = bytes.fromhex(stored.split(":")[0]) if stored else b"0" * 16
    return hmac.compare_digest(_hash_password(password, salt).encode(), stored.encode())


def _clean_login(login: str) -> str:
    login = login.strip().casefold()
    if not re.fullmatch(r"[\w.-]{2,32}", login):
        raise ClaimError("Логин: от 2 до 32 букв или цифр, без пробелов")
    return login


class ClaimError(Exception):
    """Понятная человеку причина отказа."""


def _now() -> str:
    return datetime.now(UTC).isoformat(timespec="seconds")


def _hash(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


def photo_ext(body: bytes) -> str | None:
    if body.startswith(b"\xff\xd8\xff"):
        return "jpg"
    if body.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    return None


def deadline(air_date: str) -> date:
    return date.fromisoformat(air_date) + timedelta(days=CLAIM_DAYS)


def is_expired(air_date: str) -> bool:
    return date.today() > deadline(air_date)


class Store:
    def __init__(self, data_dir: Path) -> None:
        self.photos_dir = data_dir / "photos"
        self.photos_dir.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._db = sqlite3.connect(data_dir / "claims.db", check_same_thread=False, isolation_level=None)
        self._db.row_factory = sqlite3.Row
        self._db.execute("PRAGMA journal_mode=WAL")
        self._db.executescript(_SCHEMA)
        self._migrate()

    def _migrate(self) -> None:
        """База до учёток: входили по приглашениям, вместо роли был признак manager."""
        with self._tx() as db:
            if "login" not in {r["name"] for r in db.execute("PRAGMA table_info(users)")}:
                for col, default in (("login", ""), ("role", "warehouse"), ("password", ""), ("last_login", "")):
                    db.execute(f"ALTER TABLE users ADD COLUMN {col} TEXT NOT NULL DEFAULT '{default}'")
                db.execute("UPDATE users SET role='admin' WHERE manager=1")
                db.execute("DELETE FROM tokens")
            if "plant_name" not in {r["name"] for r in db.execute("PRAGMA table_info(deals)")}:
                db.execute("ALTER TABLE deals ADD COLUMN plant_name TEXT NOT NULL DEFAULT ''")
            db.execute("CREATE UNIQUE INDEX IF NOT EXISTS users_login ON users(login) WHERE login<>''")

    def close(self) -> None:
        self._db.close()

    @contextmanager
    def _tx(self):
        with self._lock:
            self._db.execute("BEGIN IMMEDIATE")
            try:
                yield self._db
            except BaseException:
                self._db.execute("ROLLBACK")
                raise
            self._db.execute("COMMIT")

    def _all(self, sql: str, *args) -> list[sqlite3.Row]:
        with self._lock:
            return self._db.execute(sql, args).fetchall()

    def _one(self, sql: str, *args) -> sqlite3.Row | None:
        rows = self._all(sql, *args)
        return rows[0] if rows else None

    # --- люди ---
    def add_user(self, login: str, name: str, role: str) -> tuple[int, str]:
        """(id, пароль). Пароль виден один раз — в базе только хеш."""
        login, name = _clean_login(login), name.strip()[:60]
        if not name:
            raise ClaimError("Укажите имя")
        if role not in ROLES:
            raise ClaimError("Выберите роль")
        password = self._new_password()
        try:
            with self._tx() as db:
                user_id = db.execute(
                    "INSERT INTO users(login,name,role,password) VALUES(?,?,?,?)",
                    (login, name, role, _hash_password(password, secrets.token_bytes(16))),
                ).lastrowid
        except sqlite3.IntegrityError as e:
            raise ClaimError("Такой логин уже есть") from e
        return int(user_id), password

    @staticmethod
    def _new_password() -> str:
        return "".join(secrets.choice(_PASSWORD_CHARS) for _ in range(8))

    def users(self) -> list[dict]:
        return [dict(r) for r in self._all("SELECT id,login,name,role,active,last_login FROM users WHERE login<>'' ORDER BY active DESC, name")]

    def _update_user(self, user_id: int, column: str, value: object, *, logout: bool) -> None:
        with self._tx() as db:
            if not db.execute(f"UPDATE users SET {column}=? WHERE id=? AND login<>''", (value, user_id)).rowcount:
                raise ClaimError("Нет такого сотрудника")
            if logout:
                db.execute("DELETE FROM tokens WHERE user_id=?", (user_id,))

    def set_role(self, user_id: int, role: str) -> None:
        if role not in ROLES:
            raise ClaimError("Выберите роль")
        self._update_user(user_id, "role", role, logout=False)

    def set_active(self, user_id: int, active: bool) -> None:
        self._update_user(user_id, "active", int(active), logout=True)

    def reset_password(self, user_id: int) -> str:
        password = self._new_password()
        self._update_user(user_id, "password", _hash_password(password, secrets.token_bytes(16)), logout=True)
        return password

    def login(self, login: str, password: str) -> str | None:
        row = self._one("SELECT id, password FROM users WHERE login=? AND login<>'' AND active=1", login.strip().casefold())
        if not _password_ok(password, row["password"] if row else "") or row is None:
            return None
        with self._tx() as db:
            db.execute("UPDATE users SET last_login=? WHERE id=?", (_now(), row["id"]))
            return self._new_session(db, row["id"])

    def change_password(self, user_id: int, old: str, new: str) -> str:
        """Новый вход для этого устройства; остальные устройства выходят."""
        row = self._one("SELECT password FROM users WHERE id=?", user_id)
        if row is None or not _password_ok(old, row["password"]):
            raise ClaimError("Текущий пароль неверный")
        if not MIN_PASSWORD <= len(new) <= 200:
            raise ClaimError(f"Новый пароль — не короче {MIN_PASSWORD} символов")
        self._update_user(user_id, "password", _hash_password(new, secrets.token_bytes(16)), logout=True)
        with self._tx() as db:
            return self._new_session(db, user_id)

    def _new_session(self, db: sqlite3.Connection, user_id: int) -> str:
        token = secrets.token_urlsafe(32)
        db.execute("INSERT INTO tokens VALUES(?,?,'session',?)", (_hash(token), user_id, _now()))
        return token

    def logout(self, token: str) -> None:
        with self._tx() as db:
            db.execute("DELETE FROM tokens WHERE hash=?", (_hash(token),))

    def user_by_session(self, token: str) -> dict | None:
        row = self._one(
            "SELECT u.id, u.login, u.name, u.role FROM tokens t JOIN users u ON u.id=t.user_id WHERE t.hash=? AND t.kind='session' AND u.active=1",
            _hash(token),
        )
        return dict(row) if row else None

    # --- служебное ---
    def set_meta(self, key: str, value: str) -> None:
        with self._tx() as db:
            db.execute("INSERT INTO meta VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))

    def meta(self, key: str) -> str:
        row = self._one("SELECT value FROM meta WHERE key=?", key)
        return row["value"] if row else ""

    # --- сделки из программы ---
    def sync_deals(self, shipments: list[dict]) -> None:
        with self._tx() as db:
            for s in shipments:
                db.execute(
                    "INSERT INTO shipments VALUES(?,?,?) ON CONFLICT(order_id) DO UPDATE SET name=excluded.name, air_date=excluded.air_date",
                    (int(s["order_id"]), str(s["name"]), date.fromisoformat(s["air_date"]).isoformat()),
                )
                for d in s["deals"]:
                    items = [
                        {"length": str(i["length"]), "stems": int(i["stems"]), "price": float(i["price"])}
                        for i in d["items"]
                    ]
                    # У заявленной на сайте сделки портал отдаёт только заявленные стебли — длины не трогаем.
                    db.execute(
                        "INSERT INTO deals VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(deal_id) DO UPDATE SET order_id=excluded.order_id, "
                        "plant=excluded.plant, type=excluded.type, sort=excluded.sort, "
                        "invoice=excluded.invoice, portal_claim=excluded.portal_claim, portal_status=excluded.portal_status, "
                        "plant_name=CASE WHEN excluded.plant_name<>'' THEN excluded.plant_name ELSE plant_name END, "
                        "items=CASE WHEN excluded.portal_claim>0 THEN items ELSE excluded.items END",
                        (int(d["deal_id"]), int(s["order_id"]), str(d["plant"]), str(d["type"]), str(d["sort"]),
                         str(d["invoice"]), json.dumps(items), int(d.get("portal_claim") or 0), str(d.get("portal_status") or ""),
                         str(d.get("plant_name") or "")),
                    )

    # --- записи о браке ---
    def add_photo(self, user_id: int, body: bytes) -> str:
        ext = photo_ext(body)
        if ext is None:
            raise ClaimError("Это не фото JPG или PNG. Сделайте снимок камерой из этой страницы.")
        if len(body) > MAX_PHOTO_BYTES:
            raise ClaimError("Фото больше 8 МБ")
        photo_id = secrets.token_hex(16)
        (self.photos_dir / f"{photo_id}.{ext}").write_bytes(body)
        with self._tx() as db:
            db.execute("INSERT INTO photos VALUES(?,NULL,?,?,?,?)", (photo_id, user_id, ext, len(body), _now()))
        return photo_id

    def photo_path(self, photo_id: str) -> Path | None:
        row = self._one("SELECT id, ext FROM photos WHERE id=?", photo_id)
        return self.photos_dir / f"{row['id']}.{row['ext']}" if row else None

    def _check_open(self, db: sqlite3.Connection, deal_id: int) -> sqlite3.Row:
        deal = db.execute("SELECT * FROM deals WHERE deal_id=?", (deal_id,)).fetchone()
        if deal is None:
            raise ClaimError("Такой позиции нет в поставке")
        air = db.execute("SELECT air_date FROM shipments WHERE order_id=?", (deal["order_id"],)).fetchone()["air_date"]
        if is_expired(air):
            raise ClaimError(f"Срок прошёл: Biflorica принимает рекламации {CLAIM_DAYS} дней от вылета")
        claim = db.execute("SELECT state FROM claims WHERE deal_id=?", (deal_id,)).fetchone()
        if deal["portal_claim"] or (claim and claim["state"] in LOCKED):
            raise ClaimError("По этой позиции рекламация уже отправлена, дополнить её нельзя")
        return deal

    def add_entry(self, user_id: int, data: dict) -> int:
        client_id = str(data.get("client_id") or "")
        if not re.fullmatch(r"[\w-]{8,64}", client_id):
            raise ClaimError("Обновите страницу и попробуйте ещё раз")
        try:
            deal_id, reason = int(data["deal_id"]), int(data["reason_id"])
            qty = {str(k): int(v) for k, v in dict(data["qty"]).items() if int(v) != 0}
            photos = [str(p) for p in data["photos"]]
        except (KeyError, TypeError, ValueError) as e:
            raise ClaimError("Заполнены не все поля") from e
        if reason not in REASONS:
            raise ClaimError("Выберите проблему")
        if not qty or min(qty.values()) < 0:
            raise ClaimError("Укажите, сколько стеблей с браком")
        if not photos:
            raise ClaimError("Добавьте хотя бы одно фото: без него Biflorica рекламацию не примет")
        if len(photos) > MAX_PHOTOS_PER_ENTRY or len(set(photos)) != len(photos):
            raise ClaimError(f"Не больше {MAX_PHOTOS_PER_ENTRY} разных фото за раз")
        with self._tx() as db:
            # Повтор после обрыва связи — та же запись, а не вторая.
            done = db.execute("SELECT id FROM entries WHERE client_id=? AND user_id=?", (client_id, user_id)).fetchone()
            if done:
                return int(done["id"])
            deal = self._check_open(db, deal_id)
            stems = {i["length"]: i["stems"] for i in json.loads(deal["items"])}
            used: dict[str, int] = {}
            for row in db.execute("SELECT qty FROM entries WHERE deal_id=?", (deal_id,)):
                for length, n in json.loads(row["qty"]).items():
                    used[length] = used.get(length, 0) + n
            for length, n in qty.items():
                free = stems.get(length, 0) - used.get(length, 0)
                if n > free:
                    raise ClaimError(f"{length} см: можно указать не больше {max(free, 0)}")
            marks = ",".join("?" * len(photos))
            found = db.execute(
                f"SELECT size FROM photos WHERE id IN ({marks}) AND entry_id IS NULL AND user_id=?", (*photos, user_id)
            ).fetchall()
            if len(found) != len(photos):
                raise ClaimError("Фото не загрузились, добавьте их ещё раз")
            total = db.execute(
                "SELECT COALESCE(SUM(p.size),0) s FROM photos p JOIN entries e ON e.id=p.entry_id WHERE e.deal_id=?", (deal_id,)
            ).fetchone()["s"]
            if total + sum(r["size"] for r in found) > MAX_DEAL_BYTES:
                raise ClaimError("Слишком много фото по этой позиции: Biflorica принимает до 20 МБ")
            entry_id = int(
                db.execute(
                    "INSERT INTO entries(client_id,deal_id,qty,reason_id,note,user_id,created) VALUES(?,?,?,?,?,?,?)",
                    (client_id, deal_id, json.dumps(qty), reason, str(data.get("note") or "").strip()[:500], user_id, _now()),
                ).lastrowid
            )
            db.execute(f"UPDATE photos SET entry_id=? WHERE id IN ({marks})", (entry_id, *photos))
            db.execute("DELETE FROM claims WHERE deal_id=? AND state IN ('error','dry')", (deal_id,))
            return entry_id

    def delete_entry(self, user: dict, entry_id: int) -> None:
        with self._tx() as db:
            row = db.execute("SELECT * FROM entries WHERE id=?", (entry_id,)).fetchone()
            if row is None:
                return
            if row["user_id"] != user["id"] and "send" not in rights(user["role"]):
                raise ClaimError("Удалить может тот, кто добавил, или старший")
            self._check_open(db, row["deal_id"])
            files = [self.photos_dir / f"{p['id']}.{p['ext']}" for p in db.execute("SELECT * FROM photos WHERE entry_id=?", (entry_id,))]
            db.execute("DELETE FROM photos WHERE entry_id=?", (entry_id,))
            db.execute("DELETE FROM entries WHERE id=?", (entry_id,))
            db.execute("DELETE FROM claims WHERE deal_id=? AND state IN ('error','dry')", (row["deal_id"],))
        for path in files:
            path.unlink(missing_ok=True)

    # --- просмотр ---
    def shipments(self) -> list[dict]:
        return [
            {**dict(r), "deadline": deadline(r["air_date"]).isoformat(), "expired": is_expired(r["air_date"])}
            for r in self._all(
                "SELECT s.*, (SELECT COUNT(*) FROM deals d WHERE d.order_id=s.order_id) deals, "
                "(SELECT COUNT(DISTINCT e.deal_id) FROM entries e JOIN deals d ON d.deal_id=e.deal_id WHERE d.order_id=s.order_id) marked "
                "FROM shipments s WHERE s.air_date>=? ORDER BY s.air_date DESC, s.order_id DESC",
                (date.today() - timedelta(days=365)).isoformat(),
            )
        ]

    def shipment(self, order_id: int) -> dict | None:
        head = self._one("SELECT * FROM shipments WHERE order_id=?", order_id)
        if head is None:
            return None
        photos: dict[int, list[str]] = {}
        for p in self._all(
            "SELECT p.id, p.entry_id FROM photos p JOIN entries e ON e.id=p.entry_id JOIN deals d ON d.deal_id=e.deal_id WHERE d.order_id=? ORDER BY p.rowid",
            order_id,
        ):
            photos.setdefault(p["entry_id"], []).append(p["id"])
        entries: dict[int, list[dict]] = {}
        for e in self._all(
            "SELECT e.*, u.name author FROM entries e JOIN users u ON u.id=e.user_id JOIN deals d ON d.deal_id=e.deal_id WHERE d.order_id=? ORDER BY e.id",
            order_id,
        ):
            entries.setdefault(e["deal_id"], []).append(
                {"id": e["id"], "qty": json.loads(e["qty"]), "reason_id": e["reason_id"], "note": e["note"],
                 "author": e["author"], "user_id": e["user_id"], "created": e["created"], "photos": photos.get(e["id"], [])}
            )
        claims = {c["deal_id"]: dict(c) for c in self._all("SELECT * FROM claims")}
        deals = []
        for d in self._all("SELECT * FROM deals WHERE order_id=? ORDER BY plant, type, sort, deal_id", order_id):
            c = claims.get(d["deal_id"])
            deals.append(
                {**dict(d), "items": json.loads(d["items"]), "entries": entries.get(d["deal_id"], []),
                 "state": c["state"] if c else "", "error": c["error"] if c else ""}
            )
        return {**dict(head), "deadline": deadline(head["air_date"]).isoformat(), "expired": is_expired(head["air_date"]), "deals": deals}

    # --- отправка ---
    def queue_shipment(self, user: dict, order_id: int) -> int:
        if "send" not in rights(user["role"]):
            raise ClaimError("Отправляет старший")
        with self._tx() as db:
            head = db.execute("SELECT air_date FROM shipments WHERE order_id=?", (order_id,)).fetchone()
            if head is None or is_expired(head["air_date"]):
                raise ClaimError(f"Срок прошёл: Biflorica принимает рекламации {CLAIM_DAYS} дней от вылета")
            rows = db.execute(
                "SELECT DISTINCT e.deal_id FROM entries e JOIN deals d ON d.deal_id=e.deal_id LEFT JOIN claims c ON c.deal_id=e.deal_id "
                "WHERE d.order_id=? AND d.portal_claim=0 AND (c.state IS NULL OR c.state IN ('error','dry'))",
                (order_id,),
            ).fetchall()
            for r in rows:
                db.execute(
                    "INSERT INTO claims(deal_id,state,sent_by,updated) VALUES(?,'queued',?,?) ON CONFLICT(deal_id) DO UPDATE SET "
                    "state='queued', error='', sent_by=excluded.sent_by, updated=excluded.updated",
                    (r["deal_id"], user["id"], _now()),
                )
            return len(rows)

    def queue(self) -> list[dict]:
        """Что программе отправить. sending — прошлую попытку прервали: сначала проверить на портале."""
        out = []
        for c in self._all(
            "SELECT c.state, d.* FROM claims c JOIN deals d ON d.deal_id=c.deal_id WHERE c.state IN ('queued','sending') ORDER BY c.updated"
        ):
            entries = self._all("SELECT * FROM entries WHERE deal_id=? ORDER BY id", c["deal_id"])
            photos = self._all(
                "SELECT p.id, p.ext FROM photos p JOIN entries e ON e.id=p.entry_id WHERE e.deal_id=? ORDER BY p.rowid", c["deal_id"]
            )
            out.append(
                {"deal_id": c["deal_id"], "order_id": c["order_id"], "state": c["state"], "plant": c["plant"], "sort": c["sort"],
                 **merge_entries([{**dict(e), "qty": json.loads(e["qty"])} for e in entries]),
                 "photos": [dict(p) for p in photos]}
            )
        return out

    def set_result(self, deal_id: int, state: str, error: str = "", portal_id: int | None = None) -> None:
        if state not in RESULT_STATES:
            raise ClaimError("Неизвестный статус")
        with self._tx() as db:
            db.execute(
                "UPDATE claims SET state=?, error=?, portal_id=COALESCE(?,portal_id), updated=? WHERE deal_id=? AND state IN ('queued','sending')",
                (state, error[:500], portal_id, _now(), deal_id),
            )

    def cleanup(self, *, photo_days: int = 180) -> None:
        """Фото без записи — через сутки, фото отправленных рекламаций — через photo_days."""
        now = datetime.now(UTC)
        day = (now - timedelta(days=1)).isoformat()
        old = (now - timedelta(days=photo_days)).isoformat()
        with self._tx() as db:
            rows = db.execute(
                "SELECT p.id, p.ext FROM photos p LEFT JOIN entries e ON e.id=p.entry_id LEFT JOIN claims c ON c.deal_id=e.deal_id "
                "WHERE (p.entry_id IS NULL AND p.created<?) OR (c.state='sent' AND c.updated<?)",
                (day, old),
            ).fetchall()
            db.executemany("DELETE FROM photos WHERE id=?", [(r["id"],) for r in rows])
        for r in rows:
            (self.photos_dir / f"{r['id']}.{r['ext']}").unlink(missing_ok=True)


def merge_entries(entries: list[dict]) -> dict:
    """Все записи по сделке → одна рекламация: стебли складываются, проблема — где стеблей больше,
    подробности каждой записи уходят в комментарий (так же пишут сейчас вручную)."""
    qty: dict[str, int] = {}
    by_reason: dict[int, int] = {}
    lines = []
    for e in entries:
        parts = []
        for length, n in sorted(e["qty"].items(), key=lambda kv: int(re.sub(r"\D", "", kv[0]) or 0)):
            qty[length] = qty.get(length, 0) + n
            by_reason[e["reason_id"]] = by_reason.get(e["reason_id"], 0) + n
            parts.append(f"{length} см - {n} шт")
        text = ", ".join(parts) + f": {REASONS[e['reason_id']].lower()}"
        lines.append(text + (f", {e['note']}" if e["note"] else ""))
    reason = max(by_reason, key=lambda r: by_reason[r]) if by_reason else 0
    return {"qty": qty, "reason_id": reason, "comment": "\n".join(lines)}
