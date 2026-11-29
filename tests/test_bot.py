from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import patch
from io import BytesIO

from openpyxl import load_workbook

import bot


class FakeMessage:
    def __init__(self, chat=None, message_id=11, location=None):
        self.chat = chat or SimpleNamespace(type="private")
        self.chat_id = getattr(self.chat, "id", 9001)
        self.message_id = message_id
        self.location = location
        self.text = None
        self.caption = None
        self.photo = None
        self.reply_markup = None
        self.replies = []

    async def reply_text(self, text, **kwargs):
        self.replies.append((text, kwargs))
        return self

    async def edit_message_text(self, text, **kwargs):
        self.text = text
        self.reply_markup = kwargs.get("reply_markup")
        return self


class FakeQuery:
    def __init__(self, data, message):
        self.data = data
        self.message = message
        self.answers = []

    async def answer(self, text=None, **kwargs):
        self.answers.append(text)

    async def edit_message_text(self, text, **kwargs):
        return await self.message.edit_message_text(text, **kwargs)


class FakeBot:
    def __init__(self):
        self.sent = []
        self.edited = []

    async def send_message(self, **kwargs):
        self.sent.append(kwargs)
        return SimpleNamespace(chat_id=kwargs["chat_id"], message_id=20, message_thread_id=kwargs.get("message_thread_id"))

    async def edit_message_text(self, **kwargs):
        self.edited.append(kwargs)

    async def send_photo(self, **kwargs):
        self.sent.append(kwargs)
        return SimpleNamespace(chat_id=kwargs["chat_id"], message_id=21, message_thread_id=kwargs.get("message_thread_id"))

    async def send_document(self, **kwargs):
        self.sent.append(kwargs)


class BotRulesTests(unittest.TestCase):
    def test_alarm_threat_clear_and_irrelevant_posts_are_separated(self):
        alarm = bot.analyze_source_post("Повітряна тривога у Києві")
        threat = bot.analyze_source_post("Шахедна небезпека! БПЛА курсом на Київ")
        clear = bot.analyze_source_post("Відбій повітряної тривоги у Києві")
        news = bot.analyze_source_post("У Києві відкрили новий склад")
        self.assertEqual(alarm["status"], "alarm")
        self.assertEqual(threat["status"], "threat")
        self.assertEqual(clear["status"], "clear")
        self.assertIsNone(news)
        self.assertEqual(threat["types"], "дроновая")
        self.assertEqual(bot.classify_source_post("Шахедна небезпека над Києвом"), "threat")

    def test_threat_notice_does_not_claim_official_alarm(self):
        notice = bot.format_alert_notice("threat", "городе Киеве", {"дроновая"}, ["Источник"], "09:00", "09:00", 0)
        self.assertIn("СООБЩЕНИЕ ОБ УГРОЗЕ", notice)
        self.assertNotIn("объявлена воздушная тревога", notice)
        self.assertIn("Пройдите в укрытие", notice)

    def test_clear_notice_stays_actionable(self):
        notice = bot.format_alert_notice("clear", "городе Киеве", {"дроновая"}, ["Источник"], "09:00", "09:00", 0)
        self.assertIn("ОТБОЙ ВОЗДУШНОЙ ТРЕВОГИ", notice)
        self.assertIn("только после официального сообщения", notice)

    def test_cleaner_removes_ads_links_and_footer_emojis(self):
        text = "🚨 Загроза БПЛА\nНадсилайте новини в анонімний бот\n@newsfeed https://example.com\n🔄"
        cleaned = bot.clean_message_text(text)
        self.assertIn("Загроза БПЛА", cleaned)
        self.assertNotIn("анонімний бот", cleaned)
        self.assertNotIn("example.com", cleaned)
        self.assertNotIn("🔄", cleaned)

    def test_export_period_handles_month_day_and_reversed_range(self):
        month = bot.export_period(["2026-02"])
        self.assertEqual(month[0].isoformat(), "2026-02-01")
        self.assertEqual(month[1].isoformat(), "2026-02-28")
        self.assertEqual(bot.export_period(["2026-02-03"]), (month[0] + timedelta(days=2), month[0] + timedelta(days=2)))
        with self.assertRaises(ValueError):
            bot.export_period(["2026-02-10", "2026-02-01"])

    def test_spreadsheet_text_cannot_become_a_formula(self):
        self.assertEqual(bot.excel_safe_text("=1+1"), "'=1+1")
        self.assertEqual(bot.excel_safe_text("  @SUM(A1:A2)"), "'  @SUM(A1:A2)")
        self.assertEqual(bot.excel_safe_text("Обычный текст"), "Обычный текст")

    def test_issue_status_buttons_follow_the_workflow(self):
        new_callbacks = [button.callback_data for row in bot.issue_status_keyboard(7, "new", None).inline_keyboard for button in row]
        assigned_callbacks = [button.callback_data for row in bot.issue_status_keyboard(7, "assigned", 44).inline_keyboard for button in row]
        closed = bot.issue_status_keyboard(7, "closed", 44)
        self.assertEqual(new_callbacks, ["issue_assign:7", "issue_status:7:closed:0"])
        self.assertEqual(assigned_callbacks, ["issue_status:7:working:44", "issue_status:7:closed:44"])
        self.assertIsNone(closed)

    def test_employee_and_admin_menus_are_separate(self):
        with patch.object(bot, "GLOBAL_ADMIN_IDS", {99}):
            staff_data = [b.callback_data for row in bot.main_menu_keyboard(10).inline_keyboard for b in row]
            admin_data = [b.callback_data for row in bot.main_menu_keyboard(99).inline_keyboard for b in row]
            admin_panel = [b.callback_data for row in bot.admin_menu_keyboard().inline_keyboard for b in row]
        self.assertNotIn("menu:admin", staff_data)
        self.assertIn("menu:admin", admin_data)
        self.assertIn("admin:issues", admin_panel)
        self.assertIn("admin:export", admin_panel)


class DatabaseAndWorkflowTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.tempdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.tempdir.name) / "bot.sqlite3"
        self.path_patch = patch.object(bot, "DB_PATH", self.db_path)
        self.path_patch.start()
        bot.init_db()
        self.user = SimpleNamespace(id=1234, username="worker", full_name="Test Worker")
        self.chat = SimpleNamespace(id=1234, type="private")
        with bot.db_connection() as db:
            db.execute("INSERT INTO employees(user_id,full_name) VALUES(?,?)", (self.user.id, "Test Worker"))
            db.execute("INSERT INTO subscribers(chat_id) VALUES(?)", (self.chat.id,))
        self.context = SimpleNamespace(user_data={}, application=SimpleNamespace(bot_data={"admin_ids": set()}), bot=FakeBot())

    def tearDown(self):
        self.path_patch.stop()
        self.tempdir.cleanup()

    async def test_database_migrations_are_repeatable_and_include_workflow_fields(self):
        bot.init_db()
        with bot.db_connection() as db:
            attendance = {row[1] for row in db.execute("PRAGMA table_info(attendance)")}
            tasks = {row[1] for row in db.execute("PRAGMA table_info(tasks)")}
            issues = {row[1] for row in db.execute("PRAGMA table_info(warehouse_issues)")}
            recipients = {row[1] for row in db.execute("PRAGMA table_info(task_recipients)")}
        self.assertTrue({"arrival_lat", "arrival_lon", "departure_lat", "departure_lon"} <= attendance)
        self.assertIn("due_start_at", tasks)
        self.assertIn("message_chat_id", issues)
        self.assertIn("is_current", recipients)
        self.assertIn("message_chat_id", recipients)

    async def test_arrival_is_not_saved_until_location_is_received(self):
        prompt = FakeMessage(self.chat)
        query = FakeQuery("attendance:in:07", prompt)
        update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=prompt, callback_query=query)
        await bot.attendance_action(update, self.context)
        with bot.db_connection() as db:
            self.assertEqual(db.execute("SELECT count(*) FROM attendance").fetchone()[0], 0)
        self.assertEqual(self.context.user_data["pending_attendance_action"]["action"], "arrival")
        location = SimpleNamespace(latitude=50.4501, longitude=30.5234)
        message = FakeMessage(self.chat, location=location)
        location_update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=message)
        await bot.collect_attendance_location(location_update, self.context)
        with bot.db_connection() as db:
            row = db.execute("SELECT arrival_at,arrival_lat,arrival_lon FROM attendance").fetchone()
        self.assertIsNotNone(row[0])
        self.assertAlmostEqual(row[1], 50.4501)
        self.assertAlmostEqual(row[2], 30.5234)
        self.assertNotIn("pending_attendance_action", self.context.user_data)

    async def test_departure_subtracts_recorded_break_and_saves_coordinates(self):
        now = datetime.now(bot.LOCAL_TZ)
        started = (now - timedelta(hours=9)).isoformat(timespec="minutes")
        work_date = now.date().isoformat()
        with bot.db_connection() as db:
            db.execute("INSERT INTO attendance(work_date,user_id,employee_name,shift_code,arrival_at,break_minutes) VALUES(?,?,?,?,?,60)",
                       (work_date,self.user.id,"Test Worker","07",started))
        self.context.user_data["pending_attendance_action"] = {"action":"departure","work_date":work_date}
        message = FakeMessage(self.chat, location=SimpleNamespace(latitude=50.4, longitude=30.5))
        update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=message)
        await bot.collect_attendance_location(update, self.context)
        with bot.db_connection() as db:
            row = db.execute("SELECT worked_minutes,overtime_minutes,review_required,departure_lat,departure_lon FROM attendance").fetchone()
        self.assertGreaterEqual(row[0], 478)
        self.assertLessEqual(row[0], 480)
        self.assertEqual(row[1], 0)
        self.assertEqual(row[2], 0)
        self.assertAlmostEqual(row[3], 50.4)
        self.assertAlmostEqual(row[4], 30.5)

    async def test_excel_export_contains_employee_totals_and_location_links(self):
        now = datetime.now(bot.LOCAL_TZ)
        work_date = now.date().isoformat()
        arrival = now.replace(hour=7, minute=0, second=0, microsecond=0).isoformat()
        departure = now.replace(hour=16, minute=0, second=0, microsecond=0).isoformat()
        with bot.db_connection() as db:
            db.execute(
                "INSERT INTO attendance(work_date,user_id,employee_name,shift_code,arrival_at,arrival_actor,departure_at,departure_actor,break_minutes,worked_minutes,overtime_minutes,review_required,arrival_lat,arrival_lon,departure_lat,departure_lon) "
                "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (work_date,self.user.id,"Test Worker","07",arrival,"@worker",departure,"@worker",60,540,60,0,50.45,30.52,50.46,30.53),
            )
        self.context.application.bot_data["admin_ids"] = {self.user.id}
        self.context.args = [work_date[:7]]
        update = SimpleNamespace(effective_message=FakeMessage(self.chat), effective_chat=self.chat, effective_user=self.user)
        await bot.export_attendance(update, self.context)
        document = self.context.bot.sent[-1]["document"]
        workbook = load_workbook(BytesIO(document.input_file_content), data_only=False)
        attendance = workbook["Облік часу"]
        self.assertIn("Открыть карту", attendance["O4"].value)
        self.assertAlmostEqual(attendance["H6"].value, 1.125)
        self.assertEqual(attendance["I6"].value, 1)
        summary = workbook["Підсумки"]
        self.assertEqual(summary["A3"].value, "Test Worker")
        self.assertEqual(summary["C3"].value, 1)

    async def test_task_location_step_shows_one_assignee_picker_and_handles_extra_text(self):
        self.context.application.bot_data["admin_ids"] = {self.user.id}
        self.context.user_data["pending_task_assignment"] = {
            "step": "location", "description": "Убрать мусор", "priority": "normal"
        }
        message = FakeMessage(self.chat)
        message.text = "Ряды 11–12"
        update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=message)
        await bot.collect_task_details(update, self.context)
        self.assertEqual(len(message.replies), 1)
        callback_values = [button.callback_data for row in message.replies[0][1]["reply_markup"].inline_keyboard for button in row]
        self.assertEqual(callback_values, ["assign_task:1234", "assign_task:cancel"])
        self.assertEqual(self.context.user_data["pending_task_assignment"]["step"], "assignee")
        extra = FakeMessage(self.chat)
        extra.text = "случайное сообщение"
        extra_update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=extra)
        await bot.collect_task_details(extra_update, self.context)
        self.assertIn("кнопкой", extra.replies[0][0])

    async def test_task_photo_caption_and_photo_then_text_create_drafts(self):
        self.context.application.bot_data["admin_ids"] = {self.user.id}
        self.context.user_data["awaiting_task_description"] = True
        captioned = FakeMessage(self.chat)
        captioned.photo = [SimpleNamespace(file_id="photo-caption")]
        captioned.caption = "Починить тележку"
        update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=captioned)
        await bot.collect_task_photo(update, self.context)
        draft = self.context.user_data["pending_task_assignment"]
        self.assertEqual(draft["description"], "Починить тележку")
        self.assertEqual(draft["photo_file_id"], "photo-caption")

        self.context.user_data.clear()
        self.context.user_data["awaiting_task_description"] = True
        photo_only = FakeMessage(self.chat)
        photo_only.photo = [SimpleNamespace(file_id="photo-only")]
        photo_update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=photo_only)
        await bot.collect_task_photo(photo_update, self.context)
        text_message = FakeMessage(self.chat)
        text_message.text = "Убрать мусор в рядах 11 и 12"
        text_update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=text_message)
        await bot.collect_task_details(text_update, self.context)
        draft = self.context.user_data["pending_task_assignment"]
        self.assertEqual(draft["description"], text_message.text)
        self.assertEqual(draft["photo_file_id"], "photo-only")

    async def test_stale_task_proof_request_does_not_claim_photo_was_saved(self):
        with bot.db_connection() as db:
            cur = db.execute("INSERT INTO tasks(description,created_by,assignee_user_id) VALUES(?,?,?)",
                             ("Переназначенная задача", 1, 5555))
            task_id = cur.lastrowid
            db.execute("INSERT INTO task_recipients(task_id,chat_id,message_id,is_current) VALUES(?,?,0,0)",
                       (task_id, self.user.id))
        self.context.user_data["task_proof_id"] = task_id
        message = FakeMessage(self.chat)
        message.photo = [SimpleNamespace(file_id="late-photo")]
        update = SimpleNamespace(effective_user=self.user, effective_chat=self.chat, effective_message=message)
        await bot.save_task_proof(update, self.context)
        self.assertIn("уже переназначено", message.replies[0][0])
        self.assertNotIn("task_proof_id", self.context.user_data)
        with bot.db_connection() as db:
            row = db.execute("SELECT completion_photo_file_id FROM task_recipients WHERE task_id=? AND chat_id=?",
                             (task_id, self.user.id)).fetchone()
        self.assertIsNone(row[0])

    async def test_issue_assignee_can_advance_status_and_stale_actor_cannot(self):
        with bot.db_connection() as db:
            cur = db.execute("INSERT INTO warehouse_issues(reporter_user_id,reporter_name,category,description,assignee_user_id,status) "
                             "VALUES(?,?,?,?,?,'assigned')", (777,"Reporter","damage","Broken pallet",self.user.id))
            issue_id = cur.lastrowid
        group = SimpleNamespace(type="supergroup", id=-100)
        card = FakeMessage(group, message_id=42)
        query = FakeQuery(f"issue_status:{issue_id}:working:{self.user.id}", card)
        update = SimpleNamespace(callback_query=query,effective_user=self.user,effective_message=card,effective_chat=group)
        await bot.update_issue_status(update, self.context)
        with bot.db_connection() as db:
            self.assertEqual(db.execute("SELECT status FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()[0], "working")

        outsider = SimpleNamespace(id=5678, username="outsider", full_name="Out Sider")
        blocked = FakeQuery(f"issue_status:{issue_id}:closed:{self.user.id}", card)
        blocked_update = SimpleNamespace(callback_query=blocked,effective_user=outsider,effective_message=card,effective_chat=group)
        await bot.update_issue_status(blocked_update, self.context)
        with bot.db_connection() as db:
            self.assertEqual(db.execute("SELECT status FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()[0], "working")

        close_query = FakeQuery(f"issue_status:{issue_id}:closed:{self.user.id}", card)
        close_update = SimpleNamespace(callback_query=close_query,effective_user=self.user,effective_message=card,effective_chat=group)
        await bot.update_issue_status(close_update, self.context)
        with bot.db_connection() as db:
            self.assertEqual(db.execute("SELECT status FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()[0], "closed")

    async def test_relay_groups_repeat_alarm_sources_and_keeps_clear_in_same_flow(self):
        fake_bot = FakeBot()
        channel = SimpleNamespace(title="Сигнал", username="signal")
        def message(text, message_id, source=channel):
            return SimpleNamespace(message=text, entities=[], date=datetime.now(timezone.utc), photo=None, video=None,
                                   id=message_id, chat=source)
        with patch.object(bot, "subscriber_ids", return_value=[1234]), patch.object(bot, "forum_destination", return_value=(900, 77)):
            await bot.relay_message(None, fake_bot, message("Повітряна тривога у Києві", 1))
            channel2 = SimpleNamespace(title="Мониторинг", username="monitor")
            await bot.relay_message(None, fake_bot, message("БПЛА курсом на Київ", 2, channel2))
            self.assertEqual(len(fake_bot.sent), 1)
            self.assertEqual(len(fake_bot.edited), 1)
            await bot.relay_message(None, fake_bot, message("Відбій повітряної тривоги у Києві", 3))
        with bot.db_connection() as db:
            alarm = db.execute("SELECT 1 FROM alert_events WHERE event_key='active_alarm'").fetchone()
            clear = db.execute("SELECT status FROM alert_events WHERE event_key='active_clear'").fetchone()
        self.assertIsNone(alarm)
        self.assertEqual(clear[0], "clear")


if __name__ == "__main__":
    unittest.main()
