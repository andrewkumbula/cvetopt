"""Отправка рекламации на поддельном Biflorica: окно устроено как настоящее, сервер всё записывает."""

import asyncio
import json
import tempfile
import threading
import unittest
from datetime import date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from unittest import mock
from urllib.parse import parse_qs, urlparse

from playwright.async_api import async_playwright

from cvetopt.claims import portal
from cvetopt.claims.portal import (
    ClaimJob, FormRow, PortalError, check_payload, confirm_sent, parse_claim_form, plan_rows, submit_claim,
)

DEAL = 70
PAGE = """<!DOCTYPE html><meta charset=utf-8><style>.modal{display:none}.modal.in{display:block}</style><table>
<tr ng-repeat="request_row in x" data-d=69><td><button class=btn-reclamation-create>x</button></tr>
<tr ng-repeat="request_row in x" data-d=70><td><button class=btn-reclamation-create>x</button></tr></table>
<div id=bf-create-reclamation-dialog class=modal><table class=cr-sizes-table id=T></table>
<div id=fine-uploader-gallery><input type=file multiple></div>
<div class=ui-select-container><span class=ui-select-toggle>v</span><ul id=U hidden></ul></div>
<textarea ng-model="reclamation.edited.comment"></textarea><button id=S>Отправить</button><button>Закрыть</button></div>
<div class="modal bf-reclamation-info-dialog" id=I>ok</div>
<script>
let deal=0,items=[],up=[],reason=0;const q=s=>document.querySelector(s);
window.angular={element:e=>({scope:()=>({request_row:{buyer_deal_id:+(e.dataset&&e.dataset.d)},reclamation:{errors:{}}})})};
window.$=()=>({fineUploader:()=>up});
document.querySelectorAll('.btn-reclamation-create').forEach(b=>b.onclick=async()=>{deal=+b.closest('tr').dataset.d;
 const r=await(await fetch('/api/reclamations/create/deal_id/'+deal)).json();items=r.data.item.items;
 q('#T').innerHTML=items.map((x,i)=>`<tr><td><input type=checkbox id=checkPriceAdd${i}><label for=checkPriceAdd${i}>${x.length}</label><td><input disabled id=priceAdd${i} value=${x.stems}>`).join('');
 items.forEach((x,i)=>q('#checkPriceAdd'+i).onchange=e=>q('#priceAdd'+i).disabled=!e.target.checked);
 q('#bf-create-reclamation-dialog').classList.add('in')});
q('input[type=file]').onchange=async e=>{for(const f of e.target.files){const u={status:'uploading',n:f.name};up.push(u);const d=new FormData;d.append('qqfile',f);
 const r=await(await fetch('/marketPlaceNew/default/reclamationsUploads',{method:'POST',body:d})).json();u.status=r.success?'upload successful':'upload failed'}};
q('.ui-select-toggle').onclick=()=>{q('#U').hidden=false;q('#U').innerHTML=[1,2,3,4,5,6,7,8].map(n=>`<li class=ui-select-choices-row onclick="reason=${n};document.querySelector('#U').hidden=true">${n}</li>`).join('')};
q('#S').onclick=async()=>{const p=new URLSearchParams({id:0,deal_id:deal,reclamation_reason_id:reason,status:9,comment:q('textarea').value});
 const v=[];items.forEach((x,i)=>{if(q('#checkPriceAdd'+i).checked)v[i]=q('#priceAdd'+i).value});for(let i=0;i<v.length;i++)p.append('items[]',v[i]??'');up.forEach((u,i)=>p.set(`files[${i}]`,'u__'+u.n));
 const r=await fetch('/api/reclamations/create/deal_id/'+deal,{method:'POST',body:p});const j=await r.json();
 if(!j.errors.length){q('#bf-create-reclamation-dialog').classList.remove('in');q('#I').classList.add('in');fetch('/api/reclamations/forConsideration/id/'+deal)}};
</script>"""


class FakePortal:
    def __init__(self):
        self.claim = {"id": 0, "status_id": None}
        self.mutations, self.create_body = [], None
        self.answer_500 = self.lose_request = False
        fake = self

        class H(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def out(self, body, ctype="application/json", code=200):
                raw = body.encode() if isinstance(body, str) else json.dumps(body).encode()
                self.send_response(code)
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)

            def do_GET(self):
                path = urlparse(self.path).path
                if "forConsideration" in path:
                    fake.mutations.append("GET " + path)
                    fake.claim["status_id"] = 1
                    self.out({"data": {}, "errors": []})
                elif "/reclamations/create/" in path:
                    self.out({"data": {"item": {
                        **fake.claim, "deal_info": "AAA-Роза-Mix-60/70", "status": "В работе" if fake.claim["id"] else "",
                        "items": [{"type": "Роза", "sort": "Mix", "length": n, "stems": s, "price": "0.30"} for n, s in (("60", 50), ("70", 275))],
                    }}, "errors": []})
                else:
                    self.out(PAGE, "text/html")

            def do_POST(self):
                body = self.rfile.read(int(self.headers.get("Content-Length") or 0))
                fake.mutations.append("POST " + self.path)
                if "reclamationsUploads" in self.path:
                    return self.out({"success": True})
                fake.create_body = {k: v if k == "items[]" else v[0] for k, v in parse_qs(body.decode(), keep_blank_values=True).items()}
                if not fake.lose_request:
                    fake.claim = {"id": 555, "status_id": 9 if not fake.answer_500 else 1}
                if fake.answer_500 or fake.lose_request:
                    return self.out("oops", "text/html", 500)
                self.out({"data": {}, "errors": []})

        self.http = ThreadingHTTPServer(("127.0.0.1", 0), H)
        self.base = f"http://127.0.0.1:{self.http.server_port}"
        threading.Thread(target=self.http.serve_forever, daemon=True).start()


class FetchTests(unittest.IsolatedAsyncioTestCase):
    async def fetch(self, handbook):
        async def answer(page, base, path):
            if path.startswith("/api/handbook"):
                if handbook is None:
                    raise PortalError("нет ответа")
                return handbook
            if path.startswith("/api/orders"):
                return {"list": [{"guid": 1, "adate": "20 Dec 2026", "orderName": {"text": "SO"}}]}
            if path.startswith("/api/requests"):
                return {"list": [{"buyer_deal_id": 70, "status_raw": "deal", "valid_for_reclamation": True, "invoice": "1", "farm": 69}]}
            return {"item": {"id": 0, "deal_info": "HILSEA-Роза-Mix-60", "status": "",
                             "items": [{"type": "Роза", "sort": "Mix", "length": "60", "stems": 50, "price": "0.3"}]}}

        async def log(_):
            pass

        with mock.patch.object(portal, "_get_json", answer):
            return (await portal.fetch_shipments(None, "", date(2026, 12, 26), days=25, cache={}, log=log))[0]["deals"][0]

    async def test_full_plant_name(self):
        deal = await self.fetch({"trademark": {"69": "Esmeralda Farms"}})
        self.assertEqual((deal["plant"], deal["plant_name"]), ("HILSEA", "Esmeralda Farms"))

    async def test_no_handbook_keeps_codes(self):
        for bad in (None, {}, {"trademark": []}):
            deal = await self.fetch(bad)
            self.assertEqual((deal["plant"], deal["plant_name"]), ("HILSEA", ""))


class SubmitTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        photo = Path(temp.name) / "photo_01.jpg"
        photo.write_bytes(b"\xff\xd8\xff" + b"0" * 50)
        self.fake = FakePortal()
        self.addCleanup(self.fake.http.server_close)
        self.addCleanup(self.fake.http.shutdown)
        self.pw = await async_playwright().start()
        self.addAsyncCleanup(self.pw.stop)
        self.browser = await self.pw.chromium.launch()
        self.addAsyncCleanup(self.browser.close)
        self.page = await self.browser.new_page()
        self.job = ClaimJob(DEAL, 7, "AAA", "Mix", {"70": 25}, 2, "70 см - 25 шт: гнилой цветок", [photo])

    def submit(self, live, **kw):
        return submit_claim(self.page, self.fake.base, self.job, live=live, **kw)

    async def test_check_mode_sends_nothing(self):
        res = await self.submit(live=False)
        self.assertEqual(res.state, "dry")
        self.assertEqual(self.fake.mutations, [])
        self.assertEqual(self.fake.claim["id"], 0)

    async def test_live_sends_exactly_what_was_marked(self):
        marks = []

        async def mark():
            marks.append(list(self.fake.mutations))

        res = await self.submit(live=True, before_send=mark)
        self.assertEqual((res.state, res.portal_id), ("sent", 555))
        self.assertNotIn("create", str(marks[0]))
        b = self.fake.create_body
        self.assertEqual((b["items[]"], b["reclamation_reason_id"], b["deal_id"]), (["", "25"], "2", "70"))
        self.assertEqual(sum("create" in m for m in self.fake.mutations), 1)

    async def test_existing_claim_is_never_repeated(self):
        self.fake.claim = {"id": 9, "status_id": 1}
        self.assertEqual((await self.submit(live=True)).portal_id, 9)
        self.assertEqual(self.fake.mutations, [])

    async def test_created_but_answer_lost(self):
        self.fake.answer_500 = True
        self.assertEqual((await self.submit(live=True)).portal_id, 555)

    async def test_not_created_is_reported(self):
        self.fake.lose_request = True
        with self.assertRaisesRegex(PortalError, "не создала"):
            await self.submit(live=True)

    async def test_wrong_position_or_too_many(self):
        self.job.plant = "BBB"
        with self.assertRaisesRegex(PortalError, "другая позиция"):
            await self.submit(live=True)
        self.job.plant, self.job.qty = "AAA", {"60": 51}
        with self.assertRaisesRegex(PortalError, "в сделке 50"):
            await self.submit(live=True)
        self.assertEqual(self.fake.mutations, [])

    async def test_draft_left_on_portal(self):
        self.fake.claim = {"id": 9, "status_id": 9}
        with self.assertRaisesRegex(PortalError, "черновиком"):
            await confirm_sent(self.page, self.fake.base, DEAL, tries=1)

    def setUp(self):
        old = portal.confirm_sent.__kwdefaults__["pause"]
        portal.confirm_sent.__kwdefaults__["pause"] = 0.05
        self.addCleanup(portal.confirm_sent.__kwdefaults__.__setitem__, "pause", old)


class PureTests(unittest.TestCase):
    def test_payload_check(self):
        job = ClaimJob(1, 1, "A", "B", {"60": 5}, 2, "a\nb", [Path("x")])
        rows = plan_rows([{"sort": "B", "length": n, "stems": 9} for n in ("60", "70")], job.qty)
        good = "id=0&deal_id=1&reclamation_reason_id=2&comment=a%0D%0Ab&items[]=5&files[0]=u__x"
        self.assertEqual(check_payload(job, rows, good), "")
        for bad in (good.replace("items[]=5", "items[]=50"), good + "&items[]=275", good.replace("items[]=5", "items[]=&items[]=5"), good.replace("deal_id=1", "deal_id=2"),
                    good.replace("&files[0]=u__x", ""), good.replace("id=2", "id=3")):
            self.assertTrue(check_payload(job, rows, bad), bad)

    def test_two_sorts_in_one_deal_are_not_mixed(self):
        items = [{"type": "А", "sort": s, "length": "80", "stems": 170, "price": "0.24"} for s in ("Alst White", "Alst  pink")]
        got = parse_claim_form({"id": 0, "deal_info": "E-А-Alst White-80", "items": items})
        self.assertEqual((got["plant"], got["sort"]), ("E", "Alst White / Alst pink"))
        self.assertEqual([i["length"] for i in got["items"]], ["Alst White 80", "Alst pink 80"])
        self.assertEqual(plan_rows(items, {"Alst pink 80": 30}), [FormRow("80", 0), FormRow("80", 30)])
        with self.assertRaisesRegex(PortalError, "в сделке 170"):
            plan_rows(items, {"Alst pink 80": 171})

    def test_same_sort_and_length_in_two_packs(self):
        items = [{"type": "А", "sort": "Mix", "length": "80", "stems": 170, "price": "0.24"}] * 2
        self.assertEqual(plan_rows(items, {"80": 200}), [FormRow("80", 170), FormRow("80", 30)])
        got = parse_claim_form({"id": 0, "deal_info": "E-А-Mix-80", "items": items})
        self.assertEqual(got["items"], [{"length": "80", "stems": 340, "price": 0.24}])

    def test_parse_form(self):
        item = {"id": 0, "deal_info": "A-B FARM-Роза-Pink-Mix-60", "status": "",
                "items": [{"type": "Роза", "sort": "Pink-Mix", "length": "60", "stems": 5, "price": "0.3"}]}
        self.assertEqual(parse_claim_form(item)["plant"], "A-B FARM")


if __name__ == "__main__":
    unittest.main()
