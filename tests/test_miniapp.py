from datetime import datetime, timedelta, timezone
import hashlib
import hmac
import json
from pathlib import Path
from types import SimpleNamespace
import tempfile
import time
import unittest
from unittest.mock import patch
from urllib.parse import urlencode

from aiohttp.test_utils import TestClient, TestServer

import bot
from miniapp_server import create_app, validate_init_data


def signed_init_data(user, token="test-token", auth_date=None):
    values = {"auth_date":str(auth_date or int(time.time())),"user":json.dumps(user,separators=(",",":"))}
    check = "\n".join(f"{key}={value}" for key,value in sorted(values.items()))
    secret = hmac.new(b"WebAppData",token.encode(),hashlib.sha256).digest()
    values["hash"] = hmac.new(secret,check.encode(),hashlib.sha256).hexdigest()
    return urlencode(values)


class FakeTelegramBot:
    def __init__(self):
        self.sent=[]
        self.edited=[]

    async def send_message(self, **kwargs):
        self.sent.append(kwargs)
        return SimpleNamespace(chat_id=kwargs["chat_id"],message_id=200+len(self.sent),message_thread_id=kwargs.get("message_thread_id"))

    async def send_photo(self, **kwargs):
        self.sent.append(kwargs)
        return SimpleNamespace(chat_id=kwargs["chat_id"],message_id=200+len(self.sent),message_thread_id=kwargs.get("message_thread_id"),photo=[])

    async def edit_message_text(self, **kwargs):
        self.edited.append(kwargs)

    async def edit_message_caption(self, **kwargs):
        self.edited.append(kwargs)


class MiniAppSecurityTests(unittest.TestCase):
    def test_telegram_init_data_signature_is_verified(self):
        now=int(time.time())
        signed=signed_init_data({"id":19,"first_name":"Test"},auth_date=now)
        self.assertEqual(validate_init_data(signed,"test-token",now=now)["id"],19)
        with self.assertRaises(Exception):
            validate_init_data(signed,"wrong-token",now=now)

    def test_expired_and_duplicate_init_data_are_rejected(self):
        now=int(time.time())
        expired=signed_init_data({"id":19},auth_date=now-86_401)
        with self.assertRaises(Exception):
            validate_init_data(expired,"test-token",now=now)
        signed=signed_init_data({"id":19},auth_date=now)
        with self.assertRaises(Exception):
            validate_init_data(signed+"&auth_date="+str(now),"test-token",now=now)


class MiniAppApiTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        self.tempdir=tempfile.TemporaryDirectory()
        self.db_path=Path(self.tempdir.name)/"miniapp.sqlite3"
        self.patch=patch.object(bot,"DB_PATH",self.db_path)
        self.patch.start()
        bot.init_db()
        self.user={"id":12345,"first_name":"Test","username":"test_worker"}
        with bot.db_connection() as db:
            db.execute("INSERT INTO employees(user_id,full_name,telegram_username) VALUES(?,?,?)",(self.user["id"],"Test Worker","test_worker"))
            db.execute("INSERT INTO subscribers(chat_id) VALUES(?)",(self.user["id"],))
        self.telegram_bot=FakeTelegramBot()
        app=create_app(bot,self.telegram_bot,"test-token",{self.user["id"]},{"https://app.example.test"})
        self.client=TestClient(TestServer(app))
        await self.client.start_server()
        self.auth=signed_init_data(self.user)

    async def asyncTearDown(self):
        await self.client.close()
        self.patch.stop()
        self.tempdir.cleanup()

    async def test_api_requires_signed_telegram_session_and_sets_cors(self):
        response=await self.client.get("/api/dashboard")
        self.assertEqual(response.status,401)
        response=await self.client.get("/api/dashboard",headers={"X-Telegram-Init-Data":self.auth,"Origin":"https://app.example.test"})
        self.assertEqual(response.status,200)
        self.assertEqual(response.headers.get("Access-Control-Allow-Origin"),"https://app.example.test")
        data=await response.json()
        self.assertTrue(data["registered"])
        self.assertEqual(data["name"],"Test Worker")
        self.assertTrue(data["is_admin"])

    async def test_attendance_api_requires_and_persists_location(self):
        headers={"X-Telegram-Init-Data":self.auth,"Origin":"https://app.example.test"}
        missing=await self.client.post("/api/attendance",headers=headers,json={"action":"arrival","shift":"07"})
        self.assertEqual(missing.status,400)
        saved=await self.client.post("/api/attendance",headers=headers,json={"action":"arrival","shift":"10","latitude":50.45,"longitude":30.52})
        self.assertEqual(saved.status,200)
        data=await saved.json()
        self.assertEqual(data["dashboard"]["attendance"]["today"]["shift"],"10")
        with bot.db_connection() as db:
            row=db.execute("SELECT arrival_at,arrival_lat,arrival_lon FROM attendance WHERE user_id=?",(self.user["id"],)).fetchone()
        self.assertTrue(row[0])
        self.assertAlmostEqual(row[1],50.45)
        self.assertAlmostEqual(row[2],30.52)

    async def test_api_rejects_a_tampered_init_data_payload(self):
        headers={"X-Telegram-Init-Data":self.auth+"x"}
        response=await self.client.get("/api/dashboard",headers=headers)
        self.assertEqual(response.status,401)

    async def test_app_shell_is_available_without_exposing_api_data(self):
        response=await self.client.get("/")
        self.assertEqual(response.status,200)
        html=await response.text()
        self.assertIn("GARANT",html)
        self.assertIn("telegram-web-app.js",html)

    async def test_disallowed_origin_cannot_write_attendance(self):
        headers={"X-Telegram-Init-Data":self.auth,"Origin":"https://attacker.example"}
        response=await self.client.post("/api/attendance",headers=headers,json={"action":"arrival","shift":"07","latitude":50.4,"longitude":30.5})
        self.assertEqual(response.status,403)
        with bot.db_connection() as db:
            self.assertEqual(db.execute("SELECT count(*) FROM attendance").fetchone()[0],0)
