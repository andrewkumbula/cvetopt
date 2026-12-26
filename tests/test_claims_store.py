"""Сайт рекламаций: записи о браке, вход, обмен с программой."""

import json
import sqlite3
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
from datetime import UTC, date, datetime, timedelta
from pathlib import Path

import uvicorn

from cvetopt.claims.server import create_app
from cvetopt.claims.store import ClaimError, Store, merge_entries

JPG = b"\xff\xd8\xff\xe0" + b"0" * 100
TOKEN = "t" * 32


def shipment(claim=0, items=None, days=3):
    return {
        "order_id": 7, "name": "SO", "air_date": (date.today() - timedelta(days=days)).isoformat(),
        "deals": [{
            "deal_id": 70, "plant": "AAA", "type": "Роза", "sort": "Mix", "invoice": "1#2", "portal_claim": claim,
            "items": items or [{"length": "60", "stems": 100, "price": 0.3}, {"length": "70", "stems": 50, "price": 0.4}],
        }],
    }


class StoreTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.s = Store(Path(temp.name))
        self.addCleanup(self.s.close)
        self.worker = {"id": self.s.add_user("sklad", "Кладовщик", "warehouse")[0], "role": "warehouse"}
        self.boss = {"id": self.s.add_user("boss", "Старший", "senior")[0], "role": "senior"}
        self.s.sync_deals([shipment()])
        self.n = 0

    def entry(self, qty, user=None, **kw):
        self.n += 1
        uid = (user or self.worker)["id"]
        data = {"client_id": f"client-{self.n:04d}", "deal_id": 70, "qty": qty, "reason_id": 2, "note": "",
                "photos": [self.s.add_photo(uid, JPG)], **kw}
        return self.s.add_entry(uid, data)

    def test_two_people_one_claim(self):
        self.entry({"60": 25}, note="низ коробки")
        self.entry({"60": 50, "70": 10}, self.boss, reason_id=1)
        self.assertEqual(self.s.queue_shipment(self.boss, 7), 1)
        q = self.s.queue()[0]
        self.assertEqual((q["qty"], q["reason_id"], len(q["photos"])), ({"60": 75, "70": 10}, 1, 2))
        self.assertEqual(q["comment"], "60 см - 25 шт: гнилой цветок, низ коробки\n60 см - 50 шт, 70 см - 10 шт: ломаный цветок")

    def test_not_more_than_in_deal_even_together(self):
        self.entry({"60": 80})
        with self.assertRaisesRegex(ClaimError, "не больше 20"):
            self.entry({"60": 21}, self.boss)
        with self.assertRaises(ClaimError):
            self.entry({"40": 1})

    def test_required_fields(self):
        for bad in ({"photos": []}, {"qty": {}}, {"qty": {"60": -5}}, {"reason_id": 99}, {"photos": ["../x"]}):
            with self.assertRaises(ClaimError):
                self.entry(**{"qty": {"60": 1}, **bad})

    def test_retry_after_lost_connection_is_same_entry(self):
        a = self.entry({"60": 10}, client_id="same-client")
        self.assertEqual(self.entry({"60": 10}, client_id="same-client"), a)
        self.assertEqual(len(self.s.shipment(7)["deals"][0]["entries"]), 1)

    def test_locked_while_sending_open_after_error(self):
        e = self.entry({"60": 10})
        self.s.queue_shipment(self.boss, 7)
        for call in (lambda: self.entry({"60": 1}), lambda: self.s.delete_entry(self.boss, e)):
            with self.assertRaises(ClaimError):
                call()
        self.s.set_result(70, "error", "сбой")
        self.entry({"60": 1})
        self.assertEqual(self.s.queue_shipment(self.boss, 7), 1)
        self.s.set_result(70, "sent", portal_id=5)
        self.s.set_result(70, "error", "поздний ответ")
        self.assertEqual(self.s.shipment(7)["deals"][0]["state"], "sent")
        self.assertEqual(self.s.queue_shipment(self.boss, 7), 0)

    def test_claim_made_on_site_by_hand_closes_position(self):
        self.entry({"60": 10})
        self.s.sync_deals([shipment(claim=9, items=[{"length": "60", "stems": 5, "price": 0.3}])])
        self.assertEqual(len(self.s.shipment(7)["deals"][0]["items"]), 2)
        self.assertEqual(self.s.queue_shipment(self.boss, 7), 0)
        with self.assertRaises(ClaimError):
            self.entry({"60": 1})

    def test_rights(self):
        e = self.entry({"60": 10}, self.boss)
        with self.assertRaises(ClaimError):
            self.s.queue_shipment(self.worker, 7)
        with self.assertRaises(ClaimError):
            self.s.delete_entry(self.worker, e)
        self.s.delete_entry(self.boss, e)
        self.assertEqual(list(self.s.photos_dir.iterdir()), [])

    def test_deadline_is_14_days_from_flight(self):
        self.s.sync_deals([shipment(days=14)])
        self.entry({"60": 1})
        self.s.sync_deals([shipment(days=15)])
        for call in (lambda: self.entry({"60": 1}), lambda: self.s.queue_shipment(self.boss, 7)):
            with self.assertRaisesRegex(ClaimError, "Срок"):
                call()

    def test_old_shipments_stay_for_archive(self):
        self.s.sync_deals([shipment(days=200)])
        self.assertTrue(self.s.shipments()[0]["expired"])
        self.s.sync_deals([shipment(days=400)])
        self.assertEqual(self.s.shipments(), [])

    def test_photos_are_kept_half_a_year_after_sending(self):
        self.entry({"60": 1})
        self.s.queue_shipment(self.boss, 7)
        self.s.set_result(70, "sent", portal_id=5)
        for days, left in ((179, 1), (181, 0)):
            sent = (datetime.now(UTC) - timedelta(days=days)).isoformat()
            self.s._db.execute("UPDATE claims SET updated=?", (sent,))
            self.s.cleanup()
            self.assertEqual(len(list(self.s.photos_dir.iterdir())), left)

    def test_photo_types(self):
        with self.assertRaises(ClaimError):
            self.s.add_photo(1, b"\x00\x00\x00\x18ftypheic")

    def test_accounts(self):
        with self.assertRaisesRegex(ClaimError, "уже есть"):
            self.s.add_user(" SKLAD ", "Другой", "shop")
        for login, name, role in (("a b", "Х", "shop"), ("ok", " ", "shop"), ("ok", "Х", "root")):
            with self.assertRaises(ClaimError):
                self.s.add_user(login, name, role)
        uid, password = self.s.add_user("Илья", "Илья", "admin")
        self.assertNotIn(password, str(self.s._all("SELECT * FROM users WHERE id=?", uid)[0]["password"]))
        self.assertNotIn("password", self.s.users()[0])
        self.assertIsNone(self.s.login("илья", password + "x"))
        phone, desk = self.s.login("ИЛЬЯ ", password), self.s.login("илья", password)
        self.assertEqual(self.s.user_by_session(phone)["role"], "admin")
        self.s.set_role(uid, "shop")
        self.assertEqual(self.s.user_by_session(phone)["role"], "shop")
        with self.assertRaises(ClaimError):
            self.s.change_password(uid, "не тот", "новый-пароль")
        with self.assertRaises(ClaimError):
            self.s.change_password(uid, password, "коротк")
        fresh = self.s.change_password(uid, password, "новый-пароль")
        self.assertIsNone(self.s.user_by_session(desk))
        self.assertIsNotNone(self.s.user_by_session(fresh))
        self.s.set_active(uid, False)
        self.assertIsNone(self.s.user_by_session(fresh))
        self.assertIsNone(self.s.login("илья", "новый-пароль"))
        self.s.set_active(uid, True)
        self.assertIsNotNone(self.s.login("илья", self.s.reset_password(uid)))
        self.assertIsNone(self.s.login("", ""))

    def test_old_database_is_migrated(self):
        with tempfile.TemporaryDirectory() as t:
            db = sqlite3.connect(Path(t) / "claims.db")
            db.executescript(
                "CREATE TABLE users(id INTEGER PRIMARY KEY, name TEXT NOT NULL, manager INTEGER NOT NULL DEFAULT 0, active INTEGER NOT NULL DEFAULT 1);"
                "CREATE TABLE tokens(hash TEXT PRIMARY KEY, user_id INTEGER NOT NULL, kind TEXT NOT NULL, created TEXT NOT NULL);"
                "CREATE TABLE deals(deal_id INTEGER PRIMARY KEY, order_id INTEGER NOT NULL, plant TEXT NOT NULL, type TEXT NOT NULL,"
                "sort TEXT NOT NULL, invoice TEXT NOT NULL, items TEXT NOT NULL, portal_claim INTEGER NOT NULL DEFAULT 0, portal_status TEXT NOT NULL DEFAULT '');"
                "INSERT INTO users(name,manager) VALUES('А',1),('Б',0); INSERT INTO tokens VALUES('x',1,'invite','');"
            )
            db.close()
            for _ in range(2):
                s = Store(Path(t))
                self.assertEqual([r["role"] for r in s._all("SELECT role FROM users ORDER BY id")], ["admin", "warehouse"])
                self.assertEqual(s._all("SELECT * FROM tokens"), [])
                s.sync_deals([shipment()])
                self.assertEqual(s.shipment(7)["deals"][0]["plant_name"], "")
                s.close()

    def test_plant_name_survives_sync_without_it(self):
        named = shipment()
        named["deals"][0]["plant_name"] = "AAA FLOWERS"
        self.s.sync_deals([named])
        self.s.sync_deals([shipment()])
        deal = self.s.shipment(7)["deals"][0]
        self.assertEqual((deal["plant"], deal["plant_name"]), ("AAA", "AAA FLOWERS"))

    def test_merge_empty(self):
        self.assertEqual(merge_entries([])["qty"], {})


class ServerTests(unittest.TestCase):
    n = 0

    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.app = create_app(Path(cls.temp.name), TOKEN, secure_cookie=False)
        cls.server = uvicorn.Server(uvicorn.Config(cls.app, host="127.0.0.1", port=0, log_level="error"))
        cls.thread = threading.Thread(target=cls.server.run, daemon=True)
        cls.thread.start()
        while not cls.server.started:
            time.sleep(0.02)
        cls.base = "http://127.0.0.1:%d" % cls.server.servers[0].sockets[0].getsockname()[1]

    @classmethod
    def tearDownClass(cls):
        cls.server.should_exit = True
        cls.thread.join(5)
        cls.app.state.store.close()
        cls.temp.cleanup()

    def call(self, path, body=None, cookie="", auth="", method=None):
        class NoRedirect(urllib.request.HTTPRedirectHandler):
            def redirect_request(self, *a):
                return None

        headers = {k: v for k, v in (("Cookie", cookie), ("Authorization", auth)) if v}
        data = json.dumps(body).encode() if isinstance(body, dict) else body
        req = urllib.request.Request(self.base + path, data=data, headers=headers, method=method)
        try:
            with urllib.request.build_opener(NoRedirect).open(req, timeout=10) as r:
                return r.status, r.read(), r.headers
        except urllib.error.HTTPError as e:
            return e.code, e.read(), e.headers

    def sign_in(self, login, password):
        return self.call("/login", urllib.parse.urlencode({"login": login, "password": password}).encode())

    def login(self, role="senior"):
        type(self).n += 1
        login = f"user{self.n}"
        _, password = self.app.state.store.add_user(login, "А", role)
        code, _, headers = self.sign_in(login, password)
        self.assertEqual(code, 303)
        self.assertIn("HttpOnly", headers["Set-Cookie"])
        return headers["Set-Cookie"].split(";")[0]

    def test_password_guessing_is_limited(self):
        _, password = self.app.state.store.add_user("victim", "В", "shop")
        for _ in range(10):
            self.assertEqual(self.sign_in("Victim", "bad")[0], 401)
        self.assertEqual(self.sign_in("victim", password)[0], 429)
        self.login()  # остальные входят как обычно

    def test_program_manages_accounts(self):
        auth = f"Bearer {TOKEN}"
        self.assertEqual(self.call("/api/sync/users")[0], 401)
        self.assertEqual(self.call("/api/sync/users", {"login": "x1", "name": "Х", "role": "admin"}, self.login("admin"))[0], 401)
        made = json.loads(self.call("/api/sync/users", {"login": "store1", "name": "Магазин 1", "role": "shop"}, auth=auth)[1])
        path = f"/api/sync/users/{made['id']}"
        cookie = self.sign_in("store1", made["password"])[2]["Set-Cookie"].split(";")[0]
        self.assertFalse(json.loads(self.call("/api/state", cookie=cookie)[1])["me"]["send"])
        self.call(path, {"role": "senior"}, auth=auth)
        self.assertTrue(json.loads(self.call("/api/state", cookie=cookie)[1])["me"]["send"])
        self.assertEqual(self.call(path, {"active": False}, auth=auth)[0], 200)
        self.assertEqual(self.call("/api/state", cookie=cookie)[0], 401)
        self.assertEqual(self.call(path, {}, auth=auth)[0], 422)
        self.assertEqual(self.call("/api/sync/users/999", {"reset": True}, auth=auth)[0], 422)

    def test_shop_sees_no_prices_and_cannot_send(self):
        self.call("/api/sync/deals", {"shipments": [shipment()]}, auth=f"Bearer {TOKEN}")
        shop = self.login("shop")
        self.assertNotIn(b"price", self.call("/api/shipments/7", cookie=shop)[1])
        self.assertIn(b"price", self.call("/api/shipments/7", cookie=self.login("senior"))[1])
        self.assertEqual(self.call("/api/shipments/7/send", b"", shop)[0], 422)

    def test_logout(self):
        cookie = self.login()
        self.assertEqual(self.call("/api/logout", {}, cookie)[0], 200)
        self.assertEqual(self.call("/", cookie=cookie)[0], 401)

    def test_closed_without_login(self):
        self.assertEqual(self.call("/")[0], 401)
        self.assertEqual(self.call("/brak")[0], 401)
        for path in ("/api/state", "/api/shipments/7", "/api/photos/x", "/api/sync/queue"):
            self.assertEqual(self.call(path)[0], 401, path)
        self.assertEqual(self.call("/api/sync/queue", auth="Bearer wrong")[0], 401)
        self.assertEqual(self.call("/api/sync/queue", cookie=self.login())[0], 401)

    def test_whole_path(self):
        auth = f"Bearer {TOKEN}"
        self.assertEqual(self.call("/api/sync/deals", {"shipments": [shipment()]}, auth=auth)[0], 200)
        cookie = self.login()
        self.assertEqual(self.call("/", cookie=cookie)[0], 200)
        self.assertEqual(self.call("/brak", cookie=cookie)[0], 200)
        photo = json.loads(self.call("/api/photos", JPG, cookie)[1])["id"]
        self.assertEqual(self.call(f"/api/photos/{photo}", cookie=cookie)[1], JPG)
        entry = {"client_id": "abcdefgh1", "deal_id": 70, "qty": {"60": 5}, "reason_id": 1, "note": "", "photos": [photo]}
        self.assertEqual(self.call("/api/entries", entry, cookie)[0], 200)
        self.assertEqual(self.call("/api/entries", {**entry, "client_id": "abcdefgh2"}, cookie)[0], 422)
        self.assertEqual(json.loads(self.call("/api/shipments/7/send", b"", cookie)[1]), {"queued": 1})
        queue = json.loads(self.call("/api/sync/queue?live=0", auth=auth)[1])["claims"]
        self.assertEqual(queue[0]["qty"], {"60": 5})
        self.assertEqual(self.call(f"/api/sync/photos/{photo}", auth=auth)[1], JPG)
        self.call("/api/sync/result", {"deal_id": 70, "state": "sent", "portal_id": 3}, auth=auth)
        self.assertEqual(json.loads(self.call("/api/shipments/7", cookie=cookie)[1])["deals"][0]["state"], "sent")

    def test_big_body_refused(self):
        self.assertEqual(self.call("/api/photos", b"\xff\xd8\xff" + b"0" * (8 * 1024 * 1024), self.login())[0], 413)

    def test_short_token_refused(self):
        with self.assertRaises(ValueError):
            create_app(Path(self.temp.name), "short")


if __name__ == "__main__":
    unittest.main()
