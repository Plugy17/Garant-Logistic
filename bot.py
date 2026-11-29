"""Read a Telegram source as the account owner and relay new posts to bot subscribers."""

from __future__ import annotations

import asyncio
from bisect import bisect_left
from contextlib import contextmanager
from datetime import date, datetime, timedelta, timezone
import hashlib
from io import BytesIO
import logging
import os
import re
import sqlite3
import sys
import time
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import qrcode
from telegram import (
    BotCommand,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    InputFile,
    KeyboardButton,
    MenuButtonWebApp,
    ReplyKeyboardMarkup,
    ReplyKeyboardRemove,
    Update,
    WebAppInfo,
)
from telegram.ext import (
    Application,
    ApplicationHandlerStop,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)
from telegram.error import BadRequest
from telethon import TelegramClient, events
from telethon.tl.functions.messages import CheckChatInviteRequest
from telethon.tl.types import ChatInviteAlready
from telethon.errors import PasswordHashInvalidError, SessionPasswordNeededError


ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv("APP_DATA_DIR", ROOT))
DB_PATH = Path(os.getenv("DB_PATH", DATA_DIR / "subscribers.sqlite3"))
SESSION_PATH = Path(os.getenv("SESSION_PATH", DATA_DIR / "telegram_user"))
QR_PATH = ROOT / "telegram-login.png"
LOCAL_TZ = ZoneInfo("Europe/Kyiv")
logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    level=logging.INFO,
)
logging.getLogger("httpx").setLevel(logging.WARNING)
log = logging.getLogger("alert-relay")
_ALERT_RELAY_LOCK = asyncio.Lock()


@contextmanager
def db_connection():
    """Open a short-lived SQLite connection and always commit/close it."""
    connection = sqlite3.connect(DB_PATH, timeout=15)
    try:
        yield connection
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def env_required(name: str) -> str:
    value = os.getenv(name, "").strip()
    if not value:
        raise RuntimeError(f"Не задана переменная {name}. Заполните файл .env")
    return value


def configured_admin_ids() -> set[int]:
    result: set[int] = set()
    for value in os.getenv("BOT_ADMIN_IDS", "").split(","):
        value = value.strip()
        if value:
            try:
                result.add(int(value))
            except ValueError as exc:
                raise RuntimeError("BOT_ADMIN_IDS должен содержать Telegram ID, разделённые запятыми.") from exc
    return result


def init_db() -> None:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with db_connection() as db:
        db.execute("PRAGMA journal_mode=WAL")
        db.execute("PRAGMA foreign_keys=ON")
        db.execute("CREATE TABLE IF NOT EXISTS subscribers (chat_id INTEGER PRIMARY KEY)")
        db.execute(
            """CREATE TABLE IF NOT EXISTS employees (
                user_id INTEGER PRIMARY KEY,
                full_name TEXT NOT NULL,
                telegram_username TEXT,
                updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )"""
        )
        columns = {row[1] for row in db.execute("PRAGMA table_info(subscribers)")}
        db.execute(
            """CREATE TABLE IF NOT EXISTS tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                description TEXT NOT NULL,
                created_by INTEGER NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                photo_file_id TEXT,
                progress_chat_id INTEGER,
                progress_message_id INTEGER
            )"""
        )
        task_columns = {row[1] for row in db.execute("PRAGMA table_info(tasks)")}
        if "photo_file_id" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN photo_file_id TEXT")
        if "assignee_user_id" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN assignee_user_id INTEGER")
        if "requires_progress" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN requires_progress INTEGER NOT NULL DEFAULT 0")
        if "priority" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN priority TEXT NOT NULL DEFAULT 'normal'")
        if "due_at" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN due_at TEXT")
        if "location" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN location TEXT")
        if "order_ref" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN order_ref TEXT")
        if "elapsed_seconds" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN elapsed_seconds INTEGER NOT NULL DEFAULT 0")
        if "due_start_at" not in task_columns:
            db.execute("ALTER TABLE tasks ADD COLUMN due_start_at TEXT")
        db.execute(
            """CREATE TABLE IF NOT EXISTS task_recipients (
                task_id INTEGER NOT NULL,
                chat_id INTEGER NOT NULL,
                message_chat_id INTEGER,
                message_thread_id INTEGER,
                message_id INTEGER NOT NULL,
                completed INTEGER NOT NULL DEFAULT 0,
                completed_by TEXT,
                completed_at TEXT,
                PRIMARY KEY (task_id, chat_id)
            )"""
        )
        recipient_columns = {row[1] for row in db.execute("PRAGMA table_info(task_recipients)")}
        if "has_photo" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN has_photo INTEGER NOT NULL DEFAULT 0")
        if "in_progress" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN in_progress INTEGER NOT NULL DEFAULT 0")
        if "started_by" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN started_by TEXT")
        if "started_at" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN started_at TEXT")
        if "duration_seconds" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN duration_seconds INTEGER")
        if "blocked" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN blocked INTEGER NOT NULL DEFAULT 0")
        if "blocked_reason" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN blocked_reason TEXT")
        if "completion_photo_file_id" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN completion_photo_file_id TEXT")
        if "is_current" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN is_current INTEGER NOT NULL DEFAULT 1")
        if "message_chat_id" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN message_chat_id INTEGER")
        if "message_thread_id" not in recipient_columns:
            db.execute("ALTER TABLE task_recipients ADD COLUMN message_thread_id INTEGER")
        db.execute(
            """CREATE TABLE IF NOT EXISTS forum_topics (
                category TEXT PRIMARY KEY,
                chat_id INTEGER NOT NULL,
                thread_id INTEGER NOT NULL
            )"""
        )
        db.execute(
            """CREATE TABLE IF NOT EXISTS attendance (
                work_date TEXT NOT NULL,
                user_id INTEGER NOT NULL,
                employee_name TEXT NOT NULL,
                shift_code TEXT,
                arrival_at TEXT,
                arrival_actor TEXT,
                departure_at TEXT,
                departure_actor TEXT,
                notes TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (work_date, user_id)
            )"""
        )
        attendance_columns = {row[1] for row in db.execute("PRAGMA table_info(attendance)")}
        if "shift_code" not in attendance_columns:
            db.execute("ALTER TABLE attendance ADD COLUMN shift_code TEXT")
        for column, declaration in {
            "break_started_at": "TEXT",
            "break_minutes": "INTEGER NOT NULL DEFAULT 0",
            "worked_minutes": "INTEGER",
            "workday_units": "REAL",
            "overtime_minutes": "INTEGER",
            "review_required": "INTEGER NOT NULL DEFAULT 0",
            "approved_by": "INTEGER",
            "approved_at": "TEXT",
            "arrival_lat": "REAL",
            "arrival_lon": "REAL",
            "departure_lat": "REAL",
            "departure_lon": "REAL",
        }.items():
            if column not in attendance_columns:
                db.execute(f"ALTER TABLE attendance ADD COLUMN {column} {declaration}")
        db.execute(
            """CREATE TABLE IF NOT EXISTS attendance_corrections (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                work_date TEXT NOT NULL,
                user_id INTEGER NOT NULL,
                requested_by INTEGER NOT NULL,
                arrival_at TEXT NOT NULL,
                departure_at TEXT NOT NULL,
                break_minutes INTEGER NOT NULL,
                reason TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                decided_by INTEGER,
                decided_at TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )"""
        )
        db.execute(
            """CREATE TABLE IF NOT EXISTS attendance_audit (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                work_date TEXT NOT NULL,
                user_id INTEGER NOT NULL,
                changed_by INTEGER NOT NULL,
                change_type TEXT NOT NULL,
                before_data TEXT,
                after_data TEXT NOT NULL,
                reason TEXT,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )"""
        )
        db.execute(
            """CREATE TABLE IF NOT EXISTS warehouse_issues (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                reporter_user_id INTEGER NOT NULL,
                reporter_name TEXT NOT NULL,
                category TEXT NOT NULL,
                description TEXT NOT NULL,
                location TEXT,
                photo_file_id TEXT,
                assignee_user_id INTEGER,
                status TEXT NOT NULL DEFAULT 'new',
                message_chat_id INTEGER,
                message_id INTEGER,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                started_at TEXT,
                closed_at TEXT,
                resolution TEXT
            )"""
        )
        issue_columns = {row[1] for row in db.execute("PRAGMA table_info(warehouse_issues)")}
        if "message_chat_id" not in issue_columns:
            db.execute("ALTER TABLE warehouse_issues ADD COLUMN message_chat_id INTEGER")
        db.execute(
            """CREATE TABLE IF NOT EXISTS alert_dedup (
                content_hash TEXT PRIMARY KEY,
                category TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                chat_id INTEGER NOT NULL,
                message_id INTEGER NOT NULL,
                thread_id INTEGER,
                original_text TEXT NOT NULL,
                sources TEXT NOT NULL,
                repeat_count INTEGER NOT NULL DEFAULT 0
            )"""
        )
        db.execute(
            """CREATE TABLE IF NOT EXISTS alert_events (
                event_key TEXT PRIMARY KEY,
                status TEXT NOT NULL,
                location TEXT NOT NULL,
                threat_types TEXT NOT NULL,
                sources TEXT NOT NULL,
                first_seen TEXT NOT NULL,
                last_seen TEXT NOT NULL,
                expires_at TEXT,
                chat_id INTEGER NOT NULL,
                message_id INTEGER NOT NULL,
                thread_id INTEGER,
                repeat_count INTEGER NOT NULL DEFAULT 0
            )"""
        )


def forum_destination(category: str) -> tuple[int, int] | None:
    with db_connection() as db:
        row = db.execute(
            "SELECT chat_id, thread_id FROM forum_topics WHERE category = ?",
            (category,),
        ).fetchone()
    return (row[0], row[1]) if row else None


async def remove_questions_topic(bot) -> None:
    with db_connection() as db:
        topic = db.execute("SELECT chat_id,thread_id FROM forum_topics WHERE category='questions'").fetchone()
    if topic is None:
        return
    try:
        await bot.delete_forum_topic(chat_id=topic[0], message_thread_id=topic[1])
        with db_connection() as db:
            db.execute("DELETE FROM forum_topics WHERE category='questions'")
        log.info("Удалена тема «Вопросы» из группы-форума")
    except Exception as exc:
        try:
            await bot.close_forum_topic(chat_id=topic[0], message_thread_id=topic[1])
            with db_connection() as db:
                db.execute("DELETE FROM forum_topics WHERE category='questions'")
            log.info("Тема «Вопросы» закрыта и удалена из активных разделов")
        except Exception as close_exc:
            log.warning("Не удалось удалить/закрыть тему «Вопросы»; проверьте права бота (%s, %s)",
                        type(exc).__name__, type(close_exc).__name__)


async def remove_updates_topic(bot) -> None:
    with db_connection() as db:
        topic = db.execute("SELECT chat_id,thread_id FROM forum_topics WHERE category='updates'").fetchone()
    if topic is None:
        return
    try:
        await bot.delete_forum_topic(chat_id=topic[0], message_thread_id=topic[1])
        outcome = "удалена"
    except Exception as exc:
        try:
            await bot.close_forum_topic(chat_id=topic[0], message_thread_id=topic[1])
            outcome = "закрыта и скрыта из активных тем"
        except Exception as close_exc:
            log.warning("Не удалось убрать тему новостей; проверьте права бота (%s, %s)",
                        type(exc).__name__, type(close_exc).__name__)
            return
    with db_connection() as db:
        db.execute("DELETE FROM forum_topics WHERE category='updates'")
    log.info("Тема «Новости источников» %s", outcome)


async def ensure_updates_topic(bot) -> None:
    with db_connection() as db:
        forum = db.execute("SELECT chat_id FROM forum_topics LIMIT 1").fetchone()
        present = {row[0] for row in db.execute("SELECT category FROM forum_topics")}
    if forum is None:
        return
    for category, title in (("issues", "🛠 Заявки о проблемах"),):
        if category in present:
            continue
        try:
            topic = await bot.create_forum_topic(chat_id=forum[0], name=title)
            with db_connection() as db:
                db.execute("INSERT OR REPLACE INTO forum_topics(category, chat_id, thread_id) VALUES (?, ?, ?)",
                           (category, forum[0], topic.message_thread_id))
        except Exception as exc:
            log.warning("Не удалось автоматически создать тему «%s» (%s)", title, type(exc).__name__)


async def setup_forum(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await message.reply_text("Эта команда доступна администратору бота.")
        return
    if chat.type != "private":
        await message.reply_text("Команды бота используйте в личном чате.")
        return
    pending_forum_id = context.user_data.pop("pending_forum_chat_id", None)
    if context.args:
        try:
            forum_chat_id = int(context.args[0])
        except ValueError:
            await message.reply_text("Укажите ID группы-форума: /setupforum -1001234567890")
            return
    elif pending_forum_id is not None:
        forum_chat_id = pending_forum_id
    else:
        with db_connection() as db:
            saved_forum = db.execute("SELECT chat_id FROM forum_topics LIMIT 1").fetchone()
        if saved_forum is None:
            await message.reply_text("Сначала укажите ID группы-форума: /setupforum -1001234567890")
            return
        forum_chat_id = saved_forum[0]

    bot_chat = await context.bot.get_chat(forum_chat_id)
    if not bot_chat.is_forum:
        await message.reply_text(
            "В указанной группе выключены темы. Включите их и повторите /setupforum."
        )
        return

    existing = {}
    with db_connection() as db:
        existing = dict(db.execute("SELECT category, thread_id FROM forum_topics WHERE chat_id = ?", (forum_chat_id,)))
    topic_names = {
        "alarm": "🚨 Тревога",
        "work": "👥 Рабочие оповещения",
        "tasks": "📋 Задания",
        "issues": "🛠 Заявки о проблемах",
    }
    try:
        for category, name in topic_names.items():
            thread_id = existing.get(category)
            if thread_id is None:
                topic = await context.bot.create_forum_topic(chat_id=forum_chat_id, name=name)
                thread_id = topic.message_thread_id
            with db_connection() as db:
                db.execute(
                    "INSERT OR REPLACE INTO forum_topics(category, chat_id, thread_id) VALUES (?, ?, ?)",
                    (category, forum_chat_id, thread_id),
                )
    except Exception as exc:
        log.exception("Не удалось настроить темы форума")
        await message.reply_text(
            "Не получилось создать темы. Проверьте, что бот — администратор группы и ему разрешено управлять темами. "
            f"Причина: {type(exc).__name__}."
        )
        return
    await message.reply_text(
        "Готово! Созданы разделы «Тревога», «Рабочие оповещения», «Задания» и «Заявки о проблемах». Источники мониторятся автоматически, в группу идут только тревога и отбой. Справка доступна в личном чате с ботом через /help. "
        "Добавьте сотрудников в эту группу и попросите каждого открыть бота и нажать /start."
    )


def subscriber_ids() -> list[int]:
    with db_connection() as db:
        return [row[0] for row in db.execute("SELECT chat_id FROM subscribers")]


def employee_name(user_id: int) -> str | None:
    with db_connection() as db:
        row = db.execute("SELECT full_name FROM employees WHERE user_id = ?", (user_id,)).fetchone()
    return row[0] if row else None


ISSUE_TYPES = {"damage": "Повреждение", "shortage": "Недостача", "equipment": "Поломка техники",
               "dispatch": "Задержка отгрузки", "safety": "Вопрос безопасности", "other": "Другое"}


async def begin_issue(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or not user or chat.type != "private":
        if message:
            await message.reply_text("Заявки создаются в личном чате с ботом командой /issue.")
        return
    if not employee_name(user.id):
        await message.reply_text("Сначала зарегистрируйте ФИО командой /start.")
        return
    clear_input_flow(context)
    context.user_data["issue_draft"] = {"step": "description"}
    rows = [[InlineKeyboardButton(title, callback_data=f"issue_type:{key}")]
            for key, title in ISSUE_TYPES.items()]
    rows.append([InlineKeyboardButton("Отмена", callback_data="issue_type:cancel")])
    await message.reply_text("Выберите тип заявки:", reply_markup=InlineKeyboardMarkup(rows))


async def issue_type_selected(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    if not query or not query.data or not update.effective_user:
        return
    draft = context.user_data.get("issue_draft")
    key = query.data.partition(":")[2]
    if key == "cancel":
        context.user_data.pop("issue_draft", None)
        await query.answer("Заявка отменена.")
        await query.edit_message_text("Создание заявки отменено.")
        return
    if not draft or key not in ISSUE_TYPES:
        await query.answer("Начните новую заявку через /issue.", show_alert=True)
        return
    draft["category"] = key
    draft["step"] = "description"
    await query.answer()
    await query.edit_message_text(f"Тип: {ISSUE_TYPES[key]}. Напишите, что произошло.\nВ любой момент можно отменить: /cancel")


async def handle_issue_input(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or chat.type != "private" or not user:
        return
    draft = context.user_data.get("issue_draft")
    if not draft:
        return
    if message.photo:
        if draft.get("step") != "photo":
            await message.reply_text("Сейчас фото не ожидается. Продолжите форму заявки.")
            return
        draft["photo_file_id"] = message.photo[-1].file_id
        await publish_issue(update, context)
        return
    text = (message.text or "").strip()
    if draft["step"] == "description":
        if len(text) < 4:
            await message.reply_text("Опишите проблему чуть подробнее.")
            return
        draft["description"] = text[:2000]
        draft["step"] = "location"
        await message.reply_text("Укажите зону, ряд или номер заказа. Если неизвестно, напишите «нет».")
    elif draft["step"] == "location":
        draft["location"] = "" if text.casefold() in ("нет", "не знаю", "-") else text[:300]
        draft["step"] = "photo"
        await message.reply_text("Пришлите фото, если нужно. Без фото напишите «готово». Отмена: /cancel")
    elif draft["step"] == "photo" and text.casefold() in ("готово", "нет", "без фото"):
        await publish_issue(update, context)


async def publish_issue(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, user = update.effective_message, update.effective_user
    draft = context.user_data.get("issue_draft")
    if not message or not user or not draft:
        return
    destination = forum_destination("issues")
    if not destination:
        await message.reply_text("Раздел заявок ещё не настроен. Попросите администратора настроить группу через меню.")
        return
    context.user_data.pop("issue_draft", None)
    name = employee_name(user.id) or user.full_name
    with db_connection() as db:
        cur = db.execute("INSERT INTO warehouse_issues(reporter_user_id, reporter_name, category, description, location, photo_file_id) "
                         "VALUES (?, ?, ?, ?, ?, ?)",
                         (user.id, name, draft.get("category", "other"), draft.get("description", ""),
                          draft.get("location", ""), draft.get("photo_file_id")))
        issue_id = cur.lastrowid
    chat_id, thread_id = destination
    body = (f"🛠 ЗАЯВКА #{issue_id} · {ISSUE_TYPES.get(draft.get('category'), 'Другое')}\n\n"
            f"{draft.get('description')}\n\nЗона/заказ: {draft.get('location') or 'не указано'}\n"
            f"Автор: {name}\nСтатус: Новая")
    buttons = [[InlineKeyboardButton("Назначить ответственного", callback_data=f"issue_assign:{issue_id}")]]
    try:
        if draft.get("photo_file_id"):
            await context.bot.send_photo(chat_id=chat_id, message_thread_id=thread_id,
                photo=draft["photo_file_id"], caption=f"🛠 Заявка #{issue_id} · {ISSUE_TYPES.get(draft.get('category'), 'Другое')}")
            posted = await context.bot.send_message(chat_id=chat_id, message_thread_id=thread_id,
                text=body, reply_markup=InlineKeyboardMarkup(buttons), disable_web_page_preview=True)
        else:
            posted = await context.bot.send_message(chat_id=chat_id, message_thread_id=thread_id,
                text=body, reply_markup=InlineKeyboardMarkup(buttons), disable_web_page_preview=True)
        with db_connection() as db:
            db.execute("UPDATE warehouse_issues SET message_chat_id=?,message_id=? WHERE id=?",
                       (posted.chat_id, posted.message_id, issue_id))
        await message.reply_text(
            f"✅ Заявка #{issue_id} отправлена ответственным.",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")]]),
        )
    except Exception as exc:
        log.exception("Не удалось отправить заявку в форум")
        await message.reply_text(f"Заявка сохранена, но не отправлена в тему ({type(exc).__name__}).")


def issue_status_label(status: str) -> str:
    return {"new": "Новая", "assigned": "Назначена", "working": "В работе", "closed": "Закрыта"}.get(status, "Новая")


def issue_status_keyboard(issue_id: int, status: str, assignee_id: int | None):
    rows = []
    if status == "new":
        rows.append([InlineKeyboardButton("👤 Назначить ответственного", callback_data=f"issue_assign:{issue_id}")])
    elif status == "assigned":
        rows.append([InlineKeyboardButton("🟡 Взять в работу", callback_data=f"issue_status:{issue_id}:working:{assignee_id}")])
    if status in ("new", "assigned", "working"):
        rows.append([InlineKeyboardButton("✅ Закрыть заявку", callback_data=f"issue_status:{issue_id}:closed:{assignee_id or 0}")])
    return InlineKeyboardMarkup(rows) if rows else None


def issue_card_text(issue_id: int, category: str, description: str, location: str,
                    reporter: str, status: str, assignee: str | None) -> str:
    lines = [f"🛠 ЗАЯВКА #{issue_id} · {ISSUE_TYPES.get(category, 'Другое')}", "", description, "",
             f"Зона/заказ: {location or 'не указано'}", f"Автор: {reporter}", f"Статус: {issue_status_label(status)}"]
    if assignee:
        lines.append(f"Ответственный: {assignee}")
    return "\n".join(lines)


async def refresh_issue_card(bot, issue_id: int, extra_message=None) -> None:
    with db_connection() as db:
        issue = db.execute("SELECT reporter_name,category,description,location,assignee_user_id,status,"
                            "message_chat_id,message_id FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()
        assignee = db.execute("SELECT full_name FROM employees WHERE user_id=?", (issue[4],)).fetchone() if issue and issue[4] else None
    if not issue:
        return
    text = issue_card_text(issue_id, issue[1], issue[2], issue[3] or "", issue[0], issue[5], assignee[0] if assignee else None)
    markup = issue_status_keyboard(issue_id, issue[5], issue[4])
    targets = []
    if issue[6] and issue[7]:
        targets.append((issue[6], issue[7]))
    if extra_message and (extra_message.chat_id, extra_message.message_id) not in targets:
        targets.append((extra_message.chat_id, extra_message.message_id))
    for chat_id, message_id in targets:
        try:
            await bot.edit_message_text(chat_id=chat_id, message_id=message_id, text=text,
                                        reply_markup=markup, disable_web_page_preview=True)
        except Exception as exc:
            log.warning("Не удалось обновить карточку заявки %s (%s)", issue_id, type(exc).__name__)


async def show_open_issues(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or not user or chat.type != "private" or user.id not in context.application.bot_data.get("admin_ids", set()):
        if message:
            await message.reply_text("Открытые заявки доступны администратору в личном чате.")
        return
    with db_connection() as db:
        issues = db.execute("SELECT i.id,i.reporter_name,i.category,i.description,i.location,i.assignee_user_id,i.status,"
                            "e.full_name FROM warehouse_issues i LEFT JOIN employees e ON e.user_id=i.assignee_user_id "
                            "WHERE i.status!='closed' ORDER BY i.created_at DESC LIMIT 20").fetchall()
    await message.reply_text("🛠 ЗАЯВКИ СКЛАДА\nОткрытые обращения и их текущий статус:")
    if not issues:
        await message.reply_text("✅ Открытых заявок нет.", reply_markup=InlineKeyboardMarkup(
            [[InlineKeyboardButton("← Панель руководителя", callback_data="admin:home")]]))
        return
    for issue in issues:
        text = issue_card_text(issue[0], issue[2], issue[3], issue[4] or "", issue[1], issue[6], issue[7])
        await message.reply_text(text, reply_markup=issue_status_keyboard(issue[0], issue[6], issue[5]))
    await message.reply_text("Конец списка.", reply_markup=InlineKeyboardMarkup(
        [[InlineKeyboardButton("← Панель руководителя", callback_data="admin:home")]]))


async def assign_issue_prompt(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    user = update.effective_user
    if not query or not query.data or not user:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Назначать ответственного может администратор.", show_alert=True)
        return
    issue_id = int(query.data.split(":")[1])
    with db_connection() as db:
        issue = db.execute("SELECT status FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()
        people = db.execute("SELECT e.user_id,e.full_name FROM employees e JOIN subscribers s ON s.chat_id=e.user_id "
                            "ORDER BY e.full_name COLLATE NOCASE").fetchall()
    if not issue or issue[0] == "closed":
        await query.answer("Заявка закрыта или не найдена.", show_alert=True)
        return
    rows = [[InlineKeyboardButton(name, callback_data=f"issue_setassignee:{issue_id}:{uid}")]
            for uid, name in people]
    if not rows:
        await query.answer("Сотрудники ещё не зарегистрированы.", show_alert=True)
        return
    await query.answer()
    await query.edit_message_reply_markup(reply_markup=InlineKeyboardMarkup(rows))


async def assign_issue(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Только администратор может назначить ответственного.", show_alert=True)
        return
    _, issue_id, assignee_id = query.data.split(":")
    issue_id, assignee_id = int(issue_id), int(assignee_id)
    with db_connection() as db:
        eligible = db.execute("SELECT 1 FROM employees e JOIN subscribers s ON s.chat_id=e.user_id WHERE e.user_id=?",
                              (assignee_id,)).fetchone()
        issue = db.execute("SELECT status FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()
        if not eligible or not issue or issue[0] == "closed":
            await query.answer("Сотрудник недоступен или заявка уже закрыта.", show_alert=True)
            return
        db.execute("UPDATE warehouse_issues SET assignee_user_id=?,status='assigned' WHERE id=?", (assignee_id, issue_id))
    await query.answer("Ответственный назначен.")
    await refresh_issue_card(context.bot, issue_id, query.message)
    try:
        await context.bot.send_message(chat_id=assignee_id, text=f"🛠 Вам назначена заявка #{issue_id}. Откройте раздел «Заявки о проблемах» и нажмите «Взять в работу».")
    except Exception:
        pass


async def update_issue_status(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    _, raw_id, status, raw_assignee = query.data.split(":")
    issue_id, assignee_id = int(raw_id), int(raw_assignee)
    if status not in ("working", "closed"):
        await query.answer("Неизвестный статус заявки.", show_alert=True)
        return
    with db_connection() as db:
        issue = db.execute("SELECT assignee_user_id,status,reporter_user_id FROM warehouse_issues WHERE id=?", (issue_id,)).fetchone()
    if not issue:
        await query.answer("Заявка не найдена.", show_alert=True)
        return
    admins = context.application.bot_data.get("admin_ids", set())
    if user.id != issue[0] and user.id not in admins:
        await query.answer("Только назначенный ответственный может обновить заявку.", show_alert=True)
        return
    if assignee_id != (issue[0] or 0) or issue[1] == "closed" or (status == "working" and issue[1] not in ("assigned", "working")):
        await query.answer("Статус уже изменён или действие устарело.", show_alert=True)
        return
    with db_connection() as db:
        db.execute("UPDATE warehouse_issues SET status=?, started_at=CASE WHEN ?='working' THEN COALESCE(started_at,CURRENT_TIMESTAMP) ELSE started_at END, "
                   "closed_at=CASE WHEN ?='closed' THEN CURRENT_TIMESTAMP ELSE closed_at END WHERE id=? AND status!='closed'",
                   (status,status,status,issue_id))
    await query.answer("Статус заявки обновлён.")
    await refresh_issue_card(context.bot, issue_id, query.message)
    if status == "closed":
        try:
            await context.bot.send_message(chat_id=issue[2], text=f"✅ Ваша заявка #{issue_id} закрыта.")
        except Exception:
            pass


def clean_message_text(text: str, entities=()) -> str:
    """Remove promotional footers and external links from source text."""
    link_entity_types = {
        "MessageEntityUrl",
        "MessageEntityTextUrl",
        "MessageEntityMention",
        "MessageEntityMentionName",
        "InputMessageEntityMentionName",
        "MessageEntityEmail",
    }
    boundaries = [0]
    for char in text:
        boundaries.append(boundaries[-1] + len(char.encode("utf-16-le")) // 2)
    spans = []
    for entity in entities or ():
        if type(entity).__name__ not in link_entity_types:
            continue
        start = bisect_left(boundaries, entity.offset)
        end = bisect_left(boundaries, entity.offset + entity.length)
        if start < len(boundaries) and end < len(boundaries) and boundaries[start] == entity.offset and boundaries[end] == entity.offset + entity.length:
            spans.append((start, end))
    for start, end in sorted(spans, reverse=True):
        text = text[:start] + text[end:]

    promo = re.search(
        r"(?i)(?:надсилайте|надішліть|присылайте)\s+(?:новини|новости).*?(?:анонімн\w*\s+бот|аноним\w*\s+бот)",
        text,
    )
    if promo:
        line_start = text.rfind("\n", 0, promo.start()) + 1
        text = text[:line_start]

    text = re.sub(
        r"(?im)^\s*[🔄↻♻️🔁]*\s*Моніторинг\s+Київ\s*\|\s*Підписатись\.?\s*$",
        "",
        text,
    )
    text = re.sub(
        r"(?im)^\s*.*(?:підписатись|підписатися|підписуйтесь|подписаться|подписывайтесь|subscribe|\bLIVE\b).*?$",
        "",
        text,
    )
    text = re.sub(r"(?i)(?:https?://|www\.)\S+|\bt\.me/\S+|@[\w]{5,32}", "", text)
    text = re.sub(r"(?m)\n?\s*(?:🔄|🔃|🔁|🔂|↻|⟳)\ufe0f?\s*$", "", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat = update.effective_chat
    user = update.effective_user
    message = update.effective_message
    if chat is None or user is None or message is None:
        return
    if chat.type != "private":
        await message.reply_text("Откройте личный чат с ботом и отправьте /start.")
        return
    if not employee_name(user.id):
        context.user_data["awaiting_employee_name"] = "register"
        await message.reply_text(
            "Перед началом работы укажите ФИО полностью (фамилия, имя и отчество, если есть).\n"
            "Напишите ФИО следующим сообщением."
        )
        return
    with db_connection() as db:
        db.execute("INSERT OR IGNORE INTO subscribers(chat_id) VALUES (?)", (chat.id,))
    await send_start_welcome(update)


async def send_start_welcome(update: Update) -> None:
    chat = update.effective_chat
    if chat is None or update.effective_message is None:
        return
    await update.effective_message.reply_text(
        "✅ ДОСТУП АКТИВИРОВАН\n"
        "Тревоги и отбой публикуются в группе в теме «Тревога». Рабочие объявления, задания и заявки идут в свои темы.\n\n"
        "В личном кабинете доступны отметки времени, статистика, задания и обращения.",
        reply_markup=main_menu_keyboard(update.effective_user.id) if update.effective_user else None,
    )


def main_menu_keyboard(user_id: int) -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton("⏱ Отметить смену", callback_data="menu:attendance"),
         InlineKeyboardButton("📊 Мои часы", callback_data="menu:mywork")],
        [InlineKeyboardButton("📋 Мои задания", callback_data="menu:mytasks"),
         InlineKeyboardButton("🛠 Новая заявка", callback_data="menu:issue")],
        [InlineKeyboardButton("✏️ Исправить табель", callback_data="menu:fix"),
         InlineKeyboardButton("🗒 Примечание", callback_data="menu:note")],
        [InlineKeyboardButton("👤 Профиль", callback_data="menu:profile"),
         InlineKeyboardButton("❔ Справка", callback_data="menu:help")],
    ]
    if user_id in GLOBAL_ADMIN_IDS:
        rows.append([InlineKeyboardButton("🛠 Панель администратора", callback_data="menu:admin")])
    return InlineKeyboardMarkup(rows)


def admin_menu_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("➕ Новое задание", callback_data="admin:task"),
         InlineKeyboardButton("📣 Рабочее объявление", callback_data="admin:work")],
        [InlineKeyboardButton("📥 Выгрузка табеля Excel", callback_data="admin:export"),
         InlineKeyboardButton("🔎 Проверка табеля", callback_data="admin:reviews")],
        [InlineKeyboardButton("🛠 Открытые заявки", callback_data="admin:issues")],
        [InlineKeyboardButton("🔄 Переназначить задание", callback_data="admin:reassign"),
         InlineKeyboardButton("⚙️ Настроить группу", callback_data="admin:forum")],
        [InlineKeyboardButton("← Меню сотрудника", callback_data="menu:home")],
    ])


GLOBAL_ADMIN_IDS: set[int] = set()

INPUT_FLOW_KEYS = (
    "awaiting_employee_name", "awaiting_task_description", "awaiting_work_broadcast",
    "awaiting_reassign_task_id", "awaiting_note", "awaiting_fix_text", "awaiting_forum_id",
    "pending_forum_chat_id", "pending_note_text", "pending_fix_text", "pending_task_assignment",
    "pending_task_photo", "pending_block_task", "pending_attendance_action", "task_proof_id", "issue_draft", "reassign_task_id",
)


def clear_input_flow(context: ContextTypes.DEFAULT_TYPE) -> None:
    for key in INPUT_FLOW_KEYS:
        context.user_data.pop(key, None)


async def show_main_menu(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or not user:
        return
    if chat.type != "private":
        await message.reply_text("Откройте личный чат с ботом, чтобы увидеть меню.")
        return
    await message.reply_text("🏭 РАБОЧИЙ КАБИНЕТ\nОтметки · задания · обращения\n\nВыберите нужный раздел:",
                             reply_markup=main_menu_keyboard(user.id))


async def cancel_current_flow(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat = update.effective_message, update.effective_chat
    if not message or not chat or chat.type != "private":
        return
    remove_location_keyboard = bool(context.user_data.get("pending_attendance_action"))
    cleared = any(context.user_data.get(key) for key in INPUT_FLOW_KEYS)
    clear_input_flow(context)
    await message.reply_text("Текущий ввод отменён." if cleared else "Сейчас нет активного действия для отмены.",
                             reply_markup=ReplyKeyboardRemove() if remove_location_keyboard else None)
    await message.reply_text("🏭 РАБОЧИЙ КАБИНЕТ", reply_markup=main_menu_keyboard(update.effective_user.id))


async def main_menu_action(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user or not query.message:
        return
    if query.message.chat.type != "private":
        await query.answer("Меню доступно в личном чате с ботом.", show_alert=True)
        return
    action = query.data.partition(":")[2]
    await query.answer()
    if action == "home":
        await query.edit_message_text("🏭 РАБОЧИЙ КАБИНЕТ\nОтметки · задания · обращения\n\nВыберите нужный раздел:",
                                     reply_markup=main_menu_keyboard(user.id))
    elif action == "attendance":
        await show_attendance(update, context)
    elif action == "mywork":
        await show_my_work_summary(update, context)
    elif action == "mytasks":
        await show_my_tasks(update, context)
    elif action == "issue":
        await begin_issue(update, context)
    elif action == "help":
        await show_help(update, context)
    elif action == "profile":
        await change_employee_name(update, context)
    elif action == "fix":
        clear_input_flow(context)
        context.user_data["awaiting_fix_text"] = True
        await query.message.reply_text("Введите дату, приход, уход, минуты перерыва и причину. Пример: 2026-11-17 07:00 16:00 60 пропустил отметку")
    elif action == "note":
        clear_input_flow(context)
        context.user_data["awaiting_note"] = True
        await query.message.reply_text("Напишите примечание к сегодняшней смене. Отмена: /cancel")
    elif action == "admin":
        if user.id not in context.application.bot_data.get("admin_ids", set()):
            await query.answer("Панель доступна только администратору.", show_alert=True)
            return
        await query.edit_message_text("🔐 ПАНЕЛЬ РУКОВОДИТЕЛЯ\nУправление сменами, заданиями и заявками\n\nВыберите действие:",
                                      reply_markup=admin_menu_keyboard())


async def admin_menu_action(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user or not query.message:
        return
    if query.message.chat.type != "private" or user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Доступно только администратору в личном чате.", show_alert=True)
        return
    action = query.data.partition(":")[2]
    await query.answer()
    if action == "home":
        await query.edit_message_text("🏭 РАБОЧИЙ КАБИНЕТ\nОтметки · задания · обращения\n\nВыберите нужный раздел:",
                                      reply_markup=main_menu_keyboard(user.id))
    elif action == "task":
        clear_input_flow(context)
        context.user_data["awaiting_task_description"] = True
        await query.message.reply_text("Опишите задание одним сообщением. Например: Убрать мусор в рядах 11 и 12")
    elif action == "work":
        clear_input_flow(context)
        context.user_data["awaiting_work_broadcast"] = True
        await query.message.reply_text("Напишите текст рабочего объявления. Отмена: /cancel")
    elif action == "export":
        await export_attendance(update, context)
    elif action == "reviews":
        await show_attendance_reviews(update, context)
    elif action == "issues":
        await show_open_issues(update, context)
    elif action == "reassign":
        clear_input_flow(context)
        context.user_data["awaiting_reassign_task_id"] = True
        await query.message.reply_text("Введите номер задания для переназначения. Отмена: /cancel")
    elif action == "forum":
        clear_input_flow(context)
        context.user_data["awaiting_forum_id"] = True
        await query.message.reply_text("Введите ID группы-форума. Отмена: /cancel")


async def change_employee_name(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if chat.type != "private":
        await message.reply_text("Измените ФИО в личном чате с ботом.")
        return
    value = " ".join(context.args or []).strip()
    if value:
        await save_employee_name(update, context, value, is_registration=False)
    else:
        clear_input_flow(context)
        context.user_data["awaiting_employee_name"] = "update"
        await message.reply_text("Напишите ФИО полностью следующим сообщением.")


async def collect_employee_name(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    if message is None or chat is None or chat.type != "private":
        return
    mode = context.user_data.get("awaiting_employee_name")
    if not mode:
        return
    await save_employee_name(update, context, message.text or "", is_registration=(mode == "register"))


async def save_employee_name(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    value: str,
    is_registration: bool,
) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    full_name = " ".join(value.split())
    if len(full_name) > 100 or len(full_name.split()) < 2:
        await message.reply_text("Введите ФИО полностью: минимум фамилия и имя, максимум 100 символов.")
        return
    with db_connection() as db:
        db.execute(
            "INSERT INTO employees(user_id, full_name, telegram_username, updated_at) "
            "VALUES (?, ?, ?, CURRENT_TIMESTAMP) ON CONFLICT(user_id) DO UPDATE SET "
            "full_name = excluded.full_name, telegram_username = excluded.telegram_username, "
            "updated_at = CURRENT_TIMESTAMP",
            (user.id, full_name, user.username),
        )
        if is_registration:
            db.execute("INSERT OR IGNORE INTO subscribers(chat_id) VALUES (?)", (chat.id,))
    context.user_data.pop("awaiting_employee_name", None)
    if is_registration:
        await message.reply_text(f"ФИО сохранено: {full_name}.")
        await send_start_welcome(update)
    else:
        await message.reply_text(f"ФИО обновлено: {full_name}. Новые отметки будут записываться под этим именем.")


async def work_broadcast(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user is None or update.effective_message is None or update.effective_chat is None:
        return
    admin_ids = context.application.bot_data.get("admin_ids", set())
    if update.effective_user.id not in admin_ids:
        await update.effective_message.reply_text("Эта команда доступна только администратору.")
        return
    if update.effective_chat.type != "private":
        await update.effective_message.reply_text("Отправляйте рассылку в личном чате с ботом.")
        return

    raw_text = update.effective_message.text or ""
    _, _, body = raw_text.partition(" ")
    body = body.strip()
    if not body:
        await update.effective_message.reply_text("Использование: /work текст сообщения")
        return

    text = f"👥 СОТРУДНИКИ!\n\n{body}"
    destination = forum_destination("work")
    if destination:
        chat_id, thread_id = destination
        try:
            await context.bot.send_message(
                chat_id=chat_id,
                message_thread_id=thread_id,
                text=text,
                disable_web_page_preview=True,
            )
            await update.effective_message.reply_text("Рабочее оповещение отправлено в раздел форума.")
        except Exception as exc:
            log.exception("Не удалось отправить рабочее сообщение в форум")
            await update.effective_message.reply_text(f"Не удалось отправить в форум ({type(exc).__name__}).")
        return

    recipients = subscriber_ids()
    if not recipients:
        await update.effective_message.reply_text("Нет подписчиков с включёнными рабочими оповещениями.")
        return

    async def send_work_message(chat_id: int) -> None:
        for chunk_index, offset in enumerate(range(0, len(text), 4096)):
            await context.bot.send_message(
                chat_id=chat_id,
                text=text[offset : offset + 4096],
                disable_web_page_preview=True,
                disable_notification=chunk_index > 0,
            )

    results = await asyncio.gather(
        *(send_work_message(chat_id) for chat_id in recipients),
        return_exceptions=True,
    )
    sent = sum(not isinstance(result, Exception) for result in results)
    await update.effective_message.reply_text(f"Рабочее оповещение отправлено: {sent} из {len(recipients)}.")


async def publish_work_broadcast(update: Update, context: ContextTypes.DEFAULT_TYPE, body: str) -> None:
    message, user, chat = update.effective_message, update.effective_user, update.effective_chat
    if not message or not user or not chat:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()) or chat.type != "private":
        await message.reply_text("Рабочие объявления может отправлять администратор из личного чата.")
        return
    body = body.strip()
    if not body:
        await message.reply_text("Объявление пустое. Попробуйте ещё раз.")
        return
    destination = forum_destination("work")
    try:
        if destination:
            await context.bot.send_message(chat_id=destination[0], message_thread_id=destination[1],
                text=f"👥 СОТРУДНИКИ!\n\n{body[:4000]}", disable_web_page_preview=True)
        else:
            await asyncio.gather(*(context.bot.send_message(chat_id=chat_id,
                text=f"👥 СОТРУДНИКИ!\n\n{body[:4000]}") for chat_id in subscriber_ids()))
        await message.reply_text("✅ Объявление опубликовано.")
    except Exception as exc:
        log.exception("Не удалось отправить рабочее объявление")
        await message.reply_text(f"Не удалось отправить объявление ({type(exc).__name__}).")


async def create_task(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user is None or update.effective_message is None or update.effective_chat is None:
        return
    raw_text = update.effective_message.text or ""
    match = re.match(r"^/task(?:@\w+)?(?:\s+([\s\S]*))?$", raw_text.strip(), re.IGNORECASE)
    description = match.group(1).strip() if match and match.group(1) else ""
    if not description:
        if update.effective_user.id not in context.application.bot_data.get("admin_ids", set()):
            await update.effective_message.reply_text("Эта команда доступна только администратору.")
            return
        if update.effective_chat.type != "private":
            await update.effective_message.reply_text("Создавайте задания в личном чате с ботом.")
            return
        clear_input_flow(context)
        context.user_data["awaiting_task_description"] = True
        await update.effective_message.reply_text("Опишите задание. Можно сразу приложить фото с подписью. Отмена: /cancel")
        return
    await prepare_task_assignment(update, context, description, None)


async def create_task_with_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    if message is None or not message.photo:
        return
    caption = message.caption or ""
    match = re.match(r"^/task(?:@\w+)?(?:\s+([\s\S]*))?$", caption.strip(), re.IGNORECASE)
    if not match:
        return
    description = match.group(1).strip() if match.group(1) else ""
    if not description:
        if update.effective_user is None or update.effective_user.id not in context.application.bot_data.get("admin_ids", set()):
            await message.reply_text("Эта команда доступна только администратору.")
            return
        if message.chat.type != "private":
            await message.reply_text("Создавайте задания в личном чате с ботом.")
            return
        clear_input_flow(context)
        context.user_data["awaiting_task_description"] = True
        context.user_data["pending_task_photo"] = message.photo[-1].file_id
        await message.reply_text("Фото добавлено к черновику. Напишите текст задания.")
        return
    await prepare_task_assignment(update, context, description, message.photo[-1].file_id)


async def collect_task_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, user, chat = update.effective_message, update.effective_user, update.effective_chat
    if not message or not user or not chat or chat.type != "private" or not message.photo:
        return
    if not context.user_data.get("awaiting_task_description"):
        return
    photo_id = message.photo[-1].file_id
    caption = (message.caption or "").strip()
    if re.match(r"^/task(?:@\w+)?(?:\s|$)", caption, re.IGNORECASE):
        return
    if len(caption) >= 3:
        context.user_data.pop("awaiting_task_description", None)
        await prepare_task_assignment(update, context, caption[:2000], photo_id)
        return
    context.user_data["pending_task_photo"] = photo_id
    await message.reply_text("Фото сохранено для задания. Теперь напишите текст задания.")


async def prepare_task_assignment(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    description: str,
    photo_file_id: str | None,
) -> None:
    if update.effective_user is None or update.effective_message is None or update.effective_chat is None:
        return
    if update.effective_user.id not in context.application.bot_data.get("admin_ids", set()):
        await update.effective_message.reply_text("Эта команда доступна только администратору.")
        return
    if update.effective_chat.type != "private":
        await update.effective_message.reply_text("Создавайте задания в личном чате с ботом.")
        return
    if not description:
        await update.effective_message.reply_text(
            "Напишите текст задания или приложите фото с подписью, например:\n"
            "/task Убрать мусор в рядах 11 и 12"
        )
        return

    clear_input_flow(context)

    with db_connection() as db:
        employees = db.execute(
            "SELECT e.user_id, e.full_name FROM employees e "
            "JOIN subscribers s ON s.chat_id = e.user_id "
            "ORDER BY e.full_name COLLATE NOCASE"
        ).fetchall()
    if not employees:
        await update.effective_message.reply_text(
            "Нет зарегистрированных сотрудников с включёнными заданиями. "
            "Попросите сотрудника нажать /start в личном чате с ботом."
        )
        return

    context.user_data["pending_task_assignment"] = {
        "description": description,
        "photo_file_id": photo_file_id,
        "step": "priority",
    }
    await update.effective_message.reply_text("Выберите приоритет:", reply_markup=InlineKeyboardMarkup([
        [InlineKeyboardButton("🔴 Срочно", callback_data="task_priority:urgent"),
         InlineKeyboardButton("🟠 Высокий", callback_data="task_priority:high")],
        [InlineKeyboardButton("🟡 Обычный", callback_data="task_priority:normal"),
         InlineKeyboardButton("🔵 Низкий", callback_data="task_priority:low")],
    ]))


async def choose_task_priority(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    pending = context.user_data.get("pending_task_assignment")
    if not query or not query.data or not pending:
        if query:
            await query.answer("Начните создание задания заново через /task.", show_alert=True)
        return
    priority = query.data.partition(":")[2]
    pending["priority"] = priority
    pending["step"] = "day"
    today = datetime.now(LOCAL_TZ).date()
    weekdays = ("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
    rows = [[InlineKeyboardButton(
        f"{weekdays[(today + timedelta(days=offset)).weekday()]} {(today + timedelta(days=offset)):%d.%m}",
        callback_data=f"task_day:{(today + timedelta(days=offset)).isoformat()}",
    )] for offset in range(7)]
    rows.append([InlineKeyboardButton("Без срока", callback_data="task_day:none")])
    await query.answer()
    await query.edit_message_text("Выберите день выполнения:", reply_markup=InlineKeyboardMarkup(rows))


async def choose_task_day(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    pending = context.user_data.get("pending_task_assignment")
    if not query or not query.data or not pending:
        if query:
            await query.answer("Черновик задания не найден. Начните через /task.", show_alert=True)
        return
    day = query.data.partition(":")[2]
    if day == "none":
        pending.pop("due_date", None)
        pending.pop("due_start_at", None)
        pending.pop("due_at", None)
        pending["step"] = "location"
        await query.answer()
        await query.edit_message_text("Укажите зону/ряд или номер заказа. Если не нужно, напишите «нет».")
        return
    try:
        chosen = date.fromisoformat(day)
    except ValueError:
        await query.answer("Не удалось распознать день.", show_alert=True)
        return
    if chosen < datetime.now(LOCAL_TZ).date() or chosen > datetime.now(LOCAL_TZ).date() + timedelta(days=6):
        await query.answer("Выберите один из предложенных дней.", show_alert=True)
        return
    pending["due_date"] = day
    pending["step"] = "interval"
    slots = ("07:00-09:00", "09:00-11:00", "11:00-13:00", "13:00-15:00", "15:00-17:00", "17:00-19:00")
    rows = [[InlineKeyboardButton(slot.replace("-", "–"), callback_data=f"task_time:{slot}")] for slot in slots]
    rows.append([InlineKeyboardButton("Весь день · 07:00–19:00", callback_data="task_time:07:00-19:00")])
    rows.append([InlineKeyboardButton("Свой интервал", callback_data="task_time:custom")])
    await query.answer()
    await query.edit_message_text(f"Выберите время на {chosen:%d.%m}:", reply_markup=InlineKeyboardMarkup(rows))


async def choose_task_time(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    pending = context.user_data.get("pending_task_assignment")
    if not query or not query.data or not pending or not pending.get("due_date"):
        if query:
            await query.answer("Сначала выберите день выполнения.", show_alert=True)
        return
    slot = query.data.partition(":")[2]
    if slot == "custom":
        pending["step"] = "custom_interval"
        await query.answer()
        await query.edit_message_text("Введите временной промежуток, например 08:30-12:00. Отмена: /cancel")
        return
    try:
        start_text, end_text = slot.split("-")
        start_dt = datetime.strptime(pending["due_date"] + " " + start_text, "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)
        end_dt = datetime.strptime(pending["due_date"] + " " + end_text, "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)
        if end_dt <= start_dt:
            raise ValueError
    except ValueError:
        await query.answer("Некорректный интервал времени.", show_alert=True)
        return
    pending["due_start_at"] = start_dt.isoformat(timespec="minutes")
    pending["due_at"] = end_dt.isoformat(timespec="minutes")
    pending["step"] = "location"
    await query.answer()
    await query.edit_message_text(f"Срок: {start_dt:%d.%m %H:%M}–{end_dt:%H:%M}. Теперь укажите зону/ряд или номер заказа (или «нет»).")


async def collect_task_details(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat = update.effective_message, update.effective_chat
    user = update.effective_user
    pending_block = context.user_data.get("pending_block_task")
    if not message or not chat or not user or chat.type != "private":
        return
    text = (message.text or "").strip()
    if context.user_data.get("awaiting_task_description"):
        context.user_data.pop("awaiting_task_description", None)
        if len(text) < 3:
            await message.reply_text("Напишите задание чуть подробнее.")
            return
        photo_id = context.user_data.pop("pending_task_photo", None)
        await prepare_task_assignment(update, context, text[:2000], photo_id)
        return
    if context.user_data.get("awaiting_work_broadcast"):
        context.user_data.pop("awaiting_work_broadcast", None)
        await publish_work_broadcast(update, context, text)
        return
    if context.user_data.get("awaiting_reassign_task_id"):
        context.user_data.pop("awaiting_reassign_task_id", None)
        if not text.isdigit():
            await message.reply_text("Введите номер задания цифрами или отмените через /cancel.")
            return
        await prompt_task_reassignment(update, context, int(text))
        return
    if context.user_data.get("awaiting_forum_id"):
        context.user_data.pop("awaiting_forum_id", None)
        if not text.lstrip("-").isdigit():
            await message.reply_text("ID группы должен быть числом, например -1001234567890.")
            return
        context.user_data["pending_forum_chat_id"] = int(text)
        await setup_forum(update, context)
        return
    if context.user_data.get("awaiting_note"):
        context.user_data.pop("awaiting_note", None)
        context.user_data["pending_note_text"] = text
        await add_attendance_note(update, context)
        return
    if context.user_data.get("awaiting_fix_text"):
        context.user_data.pop("awaiting_fix_text", None)
        context.user_data["pending_fix_text"] = text
        await request_attendance_correction(update, context)
        return
    if pending_block:
        with db_connection() as db:
            db.execute("UPDATE task_recipients SET blocked_reason=? WHERE task_id=? AND chat_id=? AND is_current=1",
                       (text[:500],pending_block,user.id))
        context.user_data.pop("pending_block_task", None)
        await message.reply_text("Причина блокировки добавлена к заданию.")
        return
    pending = context.user_data.get("pending_task_assignment")
    if not pending:
        return
    if pending.get("step") == "custom_interval":
        match = re.fullmatch(r"(\d{2}:\d{2})\s*[-–]\s*(\d{2}:\d{2})", text)
        try:
            if not match:
                raise ValueError
            start_dt = datetime.strptime(pending["due_date"] + " " + match.group(1), "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)
            end_dt = datetime.strptime(pending["due_date"] + " " + match.group(2), "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ)
            if end_dt <= start_dt:
                raise ValueError
        except ValueError:
            await message.reply_text("Нужен интервал в формате ЧЧ:ММ-ЧЧ:ММ, например 08:30-12:00.")
            return
        pending["due_start_at"] = start_dt.isoformat(timespec="minutes")
        pending["due_at"] = end_dt.isoformat(timespec="minutes")
        pending["step"] = "location"
        await message.reply_text(f"Срок: {start_dt:%d.%m %H:%M}–{end_dt:%H:%M}. Укажите зону/ряд или номер заказа (или «нет»).")
        return
    if pending.get("step") == "location":
        if text.casefold() not in ("нет", "-"):
            pending["location"] = text[:300]
        pending["step"] = "assignee"
        with db_connection() as db:
            employees = db.execute("SELECT e.user_id,e.full_name FROM employees e JOIN subscribers s ON s.chat_id=e.user_id ORDER BY e.full_name COLLATE NOCASE").fetchall()
        if not employees:
            context.user_data.pop("pending_task_assignment", None)
            await message.reply_text("Нет активных сотрудников для назначения задания.")
            return
        rows = [[InlineKeyboardButton(name, callback_data=f"assign_task:{uid}")] for uid,name in employees]
        rows.append([InlineKeyboardButton("Отмена", callback_data="assign_task:cancel")])
        await message.reply_text("Выберите исполнителя:", reply_markup=InlineKeyboardMarkup(rows))
        return
    if pending.get("step") == "assignee":
        await message.reply_text("Выберите исполнителя кнопкой из списка выше.")


async def choose_task_assignee(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    user = update.effective_user
    if query is None or query.message is None or user is None or not query.data:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Только администратор может назначать задания.", show_alert=True)
        return
    if query.message.chat.type != "private":
        await query.answer("Назначайте задание в личном чате с ботом.", show_alert=True)
        return
    pending = context.user_data.get("pending_task_assignment")
    if not pending:
        await query.answer("Черновик задания не найден. Отправьте /task ещё раз.", show_alert=True)
        return
    value = query.data.partition(":")[2]
    if value == "cancel":
        context.user_data.pop("pending_task_assignment", None)
        await query.answer("Создание задания отменено.")
        await query.edit_message_text("Создание задания отменено.")
        return
    try:
        assignee_user_id = int(value)
    except ValueError:
        await query.answer("Не удалось определить сотрудника.", show_alert=True)
        return
    with db_connection() as db:
        assignee = db.execute(
            "SELECT e.full_name FROM employees e JOIN subscribers s ON s.chat_id = e.user_id "
            "WHERE e.user_id = ?",
            (assignee_user_id,),
        ).fetchone()
    if assignee is None:
        await query.answer("Сотрудник не зарегистрирован или отключил задания.", show_alert=True)
        return

    context.user_data.pop("pending_task_assignment", None)
    await query.answer()
    await query.edit_message_text(f"Исполнитель: {assignee[0]}. Публикую задание…")
    await create_task_for_subscribers(
        update,
        context,
        pending["description"],
        pending["photo_file_id"],
        assignee_user_id,
        pending,
    )


async def create_task_for_subscribers(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE,
    description: str,
    photo_file_id: str | None,
    assignee_user_id: int,
    metadata: dict | None = None,
) -> None:
    if update.effective_user is None or update.effective_message is None or update.effective_chat is None:
        return
    admin_ids = context.application.bot_data.get("admin_ids", set())
    if update.effective_user.id not in admin_ids:
        await update.effective_message.reply_text("Эта команда доступна только администратору.")
        return
    if update.effective_chat.type != "private":
        await update.effective_message.reply_text("Создавайте задания в личном чате с ботом.")
        return

    if not description:
        await update.effective_message.reply_text(
            "Напишите текст задания или приложите фото с подписью:\n"
            "/task Убрать мусор в рядах 11 и 12"
        )
        return

    with db_connection() as db:
        assignee = db.execute(
            "SELECT e.full_name FROM employees e JOIN subscribers s ON s.chat_id = e.user_id "
            "WHERE e.user_id = ?",
            (assignee_user_id,),
        ).fetchone()
    if assignee is None:
        await update.effective_message.reply_text("Выбранный сотрудник не зарегистрирован или отключил задания.")
        return
    recipients = [assignee_user_id]

    with db_connection() as db:
        meta = metadata or {}
        cursor = db.execute(
            "INSERT INTO tasks(description, created_by, photo_file_id, assignee_user_id, requires_progress, priority, due_start_at, due_at, location, order_ref) "
            "VALUES (?, ?, ?, ?, 1, ?, ?, ?, ?, ?)",
            (description, update.effective_user.id, photo_file_id, assignee_user_id, meta.get("priority", "normal"),
             meta.get("due_start_at"), meta.get("due_at"), meta.get("location"), meta.get("order_ref")),
        )
        task_id = cursor.lastrowid

    priority_label = {"urgent":"Срочно", "high":"Высокий", "normal":"Обычный", "low":"Низкий"}.get((metadata or {}).get("priority"), "Обычный")
    details = f"\nПриоритет: {priority_label}"
    if (metadata or {}).get("due_at"):
        end_dt = datetime.fromisoformat(metadata["due_at"]).astimezone(LOCAL_TZ)
        start_dt = datetime.fromisoformat(metadata["due_start_at"]).astimezone(LOCAL_TZ)
        details += f"\nВыполнить: {start_dt:%d.%m} · {start_dt:%H:%M}–{end_dt:%H:%M}"
    if (metadata or {}).get("location"):
        details += f"\nЗона/заказ: {metadata['location']}"
    task_text = (
        f"📋 ЗАДАНИЕ #{task_id}!\n\n{description}\n\n"
        f"Исполнитель: {assignee[0]}{details}\nСтатус: ⏳ Ожидает выполнения"
    )
    markup = InlineKeyboardMarkup([[InlineKeyboardButton("🟡 В процессе", callback_data=f"task_progress:{task_id}")],
        [InlineKeyboardButton("⛔ Заблокировано", callback_data=f"task_block:{task_id}"),
         InlineKeyboardButton("📷 Фото результата", callback_data=f"task_proof:{task_id}")]])
    sent = 0
    destination = forum_destination("tasks")
    if destination:
        forum_chat_id, thread_id = destination
        try:
            has_photo_caption = bool(photo_file_id and len(task_text) <= 850)
            if has_photo_caption:
                message = await context.bot.send_photo(
                    chat_id=forum_chat_id,
                    message_thread_id=thread_id,
                    photo=photo_file_id,
                    caption=task_text,
                    reply_markup=markup,
                )
            else:
                if photo_file_id:
                    await context.bot.send_photo(
                        chat_id=forum_chat_id,
                        message_thread_id=thread_id,
                        photo=photo_file_id,
                        disable_notification=True,
                    )
                message = await context.bot.send_message(
                    chat_id=forum_chat_id,
                    message_thread_id=thread_id,
                    text=task_text,
                    reply_markup=markup,
                )
            with db_connection() as db:
                db.executemany(
                    "INSERT INTO task_recipients(task_id,chat_id,message_chat_id,message_thread_id,message_id,has_photo) "
                    "VALUES(?,?,?,?,?,?)",
                    [(task_id, chat_id, forum_chat_id, thread_id, message.message_id, int(has_photo_caption))
                     for chat_id in recipients],
                )
            sent = len(recipients)
        except Exception as exc:
            log.exception("Не удалось опубликовать задание %s в теме форума", task_id)
            with db_connection() as db:
                db.execute("DELETE FROM task_recipients WHERE task_id=?", (task_id,))
                db.execute("DELETE FROM tasks WHERE id=?", (task_id,))
            await update.effective_message.reply_text(f"Не удалось отправить задание в форум ({type(exc).__name__}).")
            return
    else:
        for chat_id in recipients:
            try:
                has_photo_caption = bool(photo_file_id and len(task_text) <= 850)
                if has_photo_caption:
                    message = await context.bot.send_photo(
                        chat_id=chat_id,
                        photo=photo_file_id,
                        caption=task_text,
                        reply_markup=markup,
                    )
                else:
                    if photo_file_id:
                        await context.bot.send_photo(
                            chat_id=chat_id,
                            photo=photo_file_id,
                            disable_notification=True,
                        )
                    message = await context.bot.send_message(chat_id=chat_id, text=task_text, reply_markup=markup)
                with db_connection() as db:
                    db.execute(
                        "INSERT INTO task_recipients(task_id,chat_id,message_chat_id,message_thread_id,message_id,has_photo) "
                        "VALUES(?,?,?,NULL,?,?)",
                        (task_id, chat_id, chat_id, message.message_id, int(has_photo_caption)),
                    )
                sent += 1
            except Exception as exc:
                log.error("Не удалось доставить задание %s подписчику %s (%s)", task_id, chat_id, type(exc).__name__)

    if sent == 0:
        with db_connection() as db:
            db.execute("DELETE FROM task_recipients WHERE task_id=?", (task_id,))
            db.execute("DELETE FROM tasks WHERE id=?", (task_id,))
        await update.effective_message.reply_text("Не удалось доставить задание. Проверьте, что исполнитель запустил бота, и попробуйте снова.")
        return

    summary = await update.effective_message.reply_text(
        f"📋 Задание #{task_id} {'опубликовано в теме форума' if destination else 'разослано'}: 0/{sent} выполнено."
    )
    with db_connection() as db:
        db.execute(
            "UPDATE tasks SET progress_chat_id = ?, progress_message_id = ? WHERE id = ?",
            (summary.chat_id, summary.message_id, task_id),
        )


def format_task_duration(seconds: int | None) -> str:
    if seconds is None:
        return "не зафиксировано"
    minutes = max(0, round(seconds / 60))
    if minutes == 0:
        return "меньше минуты"
    hours, minutes = divmod(minutes, 60)
    if hours and minutes:
        return f"{hours} ч {minutes} мин"
    if hours:
        return f"{hours} ч"
    return f"{minutes} мин"


async def refresh_task_progress(context: ContextTypes.DEFAULT_TYPE, task_id: int) -> None:
    with db_connection() as db:
        task = db.execute(
            "SELECT description, assignee_user_id, progress_chat_id, progress_message_id, priority, due_start_at, due_at, location, order_ref FROM tasks WHERE id = ?",
            (task_id,),
        ).fetchone()
        rows = db.execute(
            "SELECT completed, in_progress, completed_by, started_by, duration_seconds, blocked, blocked_reason FROM task_recipients "
            "WHERE task_id = ? AND is_current=1 ORDER BY chat_id",
            (task_id,),
        ).fetchall()
        assignee = db.execute("SELECT full_name FROM employees WHERE user_id = ?", (task[1],)).fetchone() if task and task[1] else None
    if task is None or task[2] is None or task[3] is None:
        return
    done = sum(bool(row[0]) for row in rows)
    doing = sum(bool(row[1]) and not bool(row[0]) for row in rows)
    total = len(rows)
    waiting = total - done - doing
    status_lines = [f"✅ Выполнено: {done}/{total}"]
    if doing:
        status_lines.append(f"🟡 В процессе: {doing}")
    if waiting:
        status_lines.append(f"⏳ Ожидает начала: {waiting}")
    blocked = [row[3] for row in rows if row[5] and not row[0]]
    if blocked:
        status_lines.append("⛔ Заблокировано")
    if assignee:
        status_lines.append(f"Исполнитель: {assignee[0]}")
    priority_label = {"urgent": "Срочно", "high": "Высокий", "normal": "Обычный", "low": "Низкий"}.get(task[4], "Обычный")
    status_lines.append(f"Приоритет: {priority_label}")
    if task[6]:
        start_dt = datetime.fromisoformat(task[5]).astimezone(LOCAL_TZ) if task[5] else datetime.fromisoformat(task[6]).astimezone(LOCAL_TZ)
        end_dt = datetime.fromisoformat(task[6]).astimezone(LOCAL_TZ)
        status_lines.append(f"Выполнить: {start_dt:%d.%m} · {start_dt:%H:%M}–{end_dt:%H:%M}")
    if task[7] or task[8]:
        status_lines.append(f"Зона/заказ: {task[7] or ''} {task[8] or ''}".strip())
    names = [row[2] for row in rows if row[0] and row[2]]
    if names:
        status_lines.append(f"Выполнили: {', '.join(names)}")
    active_names = [row[3] for row in rows if row[1] and not row[0] and row[3]]
    if active_names:
        status_lines.append(f"Выполняют: {', '.join(active_names)}")
    durations = [format_task_duration(row[4]) for row in rows if row[0] and row[4] is not None]
    if durations:
        status_lines.append(f"Время выполнения: {', '.join(durations)}")
    text = f"📋 ЗАДАНИЕ #{task_id}!\n\n{task[0]}\n\n" + "\n".join(status_lines)
    try:
        await context.bot.edit_message_text(
            chat_id=task[2],
            message_id=task[3],
            text=text,
            disable_web_page_preview=True,
        )
    except Exception as exc:
        log.warning("Не удалось обновить статус задания %s (%s)", task_id, type(exc).__name__)


async def mark_task_done(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    if query is None or query.message is None or not query.data:
        return
    try:
        task_id = int(query.data.partition(":")[2])
    except ValueError:
        await query.answer("Не удалось найти задание.", show_alert=True)
        return

    is_forum_post = query.message.chat.type != "private"
    chat_id = update.effective_user.id if is_forum_post and update.effective_user else query.message.chat_id
    user_name = (
        employee_name(update.effective_user.id) or update.effective_user.full_name
        if update.effective_user
        else "Сотрудник"
    )
    with db_connection() as db:
        recipient = db.execute(
            "SELECT completed, has_photo, in_progress, started_at FROM task_recipients WHERE task_id = ? AND chat_id = ? AND is_current=1",
            (task_id, chat_id),
        ).fetchone()
        task = db.execute(
            "SELECT description, assignee_user_id, requires_progress FROM tasks WHERE id = ?",
            (task_id,),
        ).fetchone()
        if task and task[1] is not None and (update.effective_user is None or update.effective_user.id != task[1]):
            await query.answer("Это задание назначено другому сотруднику.", show_alert=True)
            return
        if recipient is None or task is None:
            await query.answer("Это задание вам не назначено.", show_alert=True)
            return
        if recipient[0]:
            await query.answer("Вы уже отметили это задание выполненным.")
            return
        if task[2] and not recipient[2]:
            await query.answer("Сначала отметьте задание «В процессе».", show_alert=True)
            return
        duration_seconds = None
        if recipient[3]:
            start_at = datetime.fromisoformat(recipient[3])
            if start_at.tzinfo is None:
                start_at = start_at.replace(tzinfo=timezone.utc)
            duration_seconds = max(0, int((datetime.now(timezone.utc) - start_at).total_seconds()))
        cursor = db.execute(
            "UPDATE task_recipients SET completed = 1, completed_by = ?, completed_at = ?, duration_seconds = ? "
            "WHERE task_id = ? AND chat_id = ? AND completed = 0 AND is_current=1",
            (user_name, datetime.now(timezone.utc).isoformat(timespec="seconds"), duration_seconds, task_id, chat_id),
        )
        if cursor.rowcount != 1:
            await query.answer("Статус уже изменён. Обновите список заданий.", show_alert=True)
            return

    await query.answer("Отмечено как выполненное.")
    duration_line = (
        f"\nВремя выполнения: {format_task_duration(duration_seconds)}"
        if duration_seconds is not None
        else "\nВремя выполнения не записано: не нажимали «В процессе»."
    )
    completed_text = f"📋 ЗАДАНИЕ #{task_id}!\n\n{task[0]}\n\n✅ Выполнено вами: {user_name}{duration_line}"
    if recipient[1]:
        await query.edit_message_caption(caption=completed_text, reply_markup=None)
    else:
        await query.edit_message_text(completed_text, reply_markup=None)
    await refresh_task_progress(context, task_id)


async def mark_task_in_progress(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    if query is None or query.message is None or not query.data or update.effective_user is None:
        return
    try:
        task_id = int(query.data.partition(":")[2])
    except ValueError:
        await query.answer("Не удалось найти задание.", show_alert=True)
        return

    is_forum_post = query.message.chat.type != "private"
    user_id = update.effective_user.id
    recipient_chat_id = user_id if is_forum_post else query.message.chat_id
    user_name = employee_name(user_id) or update.effective_user.full_name
    with db_connection() as db:
        recipient = db.execute(
            "SELECT completed, in_progress, has_photo FROM task_recipients WHERE task_id = ? AND chat_id = ? AND is_current=1",
            (task_id, recipient_chat_id),
        ).fetchone()
        task = db.execute("SELECT description, assignee_user_id FROM tasks WHERE id = ?", (task_id,)).fetchone()
        if task and task[1] is not None and user_id != task[1]:
            await query.answer("Это задание назначено другому сотруднику.", show_alert=True)
            return
        if recipient is None or task is None:
            await query.answer("Это задание вам не назначено.", show_alert=True)
            return
        if recipient[0]:
            await query.answer("Задание уже выполнено.")
            return
        if recipient[1]:
            await query.answer("Задание уже отмечено как выполняемое.")
            return
        db.execute(
            "UPDATE task_recipients SET in_progress = 1, started_by = ?, started_at = ? "
            "WHERE task_id = ? AND chat_id = ? AND completed = 0 AND in_progress = 0 AND is_current=1",
            (user_name, datetime.now(timezone.utc).isoformat(timespec="seconds"), task_id, recipient_chat_id),
        )

    await query.answer("Статус изменён: в процессе.")
    progress_text = (
        f"📋 ЗАДАНИЕ #{task_id}!\n\n{task[0]}\n\n"
        f"Исполнитель: {user_name}\nСтатус: 🟡 В процессе"
    )
    markup = InlineKeyboardMarkup([[InlineKeyboardButton("✅ Выполнено", callback_data=f"task_done:{task_id}")],
        [InlineKeyboardButton("⛔ Заблокировано", callback_data=f"task_block:{task_id}"),
         InlineKeyboardButton("📷 Фото результата", callback_data=f"task_proof:{task_id}")]])
    if recipient[2]:
        await query.edit_message_caption(caption=progress_text, reply_markup=markup)
    else:
        await query.edit_message_text(progress_text, reply_markup=markup)
    await refresh_task_progress(context, task_id)


async def task_block_toggle(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    task_id = int(query.data.partition(":")[2])
    with db_connection() as db:
        row = db.execute("SELECT blocked, completed FROM task_recipients WHERE task_id=? AND chat_id=? AND is_current=1", (task_id,user.id)).fetchone()
        if not row:
            await query.answer("Это задание вам не назначено.", show_alert=True)
            return
        if row[1]:
            await query.answer("Задание уже закрыто.", show_alert=True)
            return
        new_value = 0 if row[0] else 1
        db.execute("UPDATE task_recipients SET blocked=? WHERE task_id=? AND chat_id=? AND is_current=1", (new_value,task_id,user.id))
    await query.answer("Задание разблокировано." if not new_value else "Зафиксировано как заблокированное.")
    if new_value:
        clear_input_flow(context)
        context.user_data["pending_block_task"] = task_id
        try:
            await context.bot.send_message(chat_id=user.id, text=f"Напишите причину блокировки задания #{task_id}.")
        except Exception:
            pass
    try:
        current = query.message.caption or query.message.text or ""
        current = re.sub(r"\n(?:⛔ Статус: заблокировано|↩️ Статус: выполнение возобновлено)", "", current)
        current += "\n" + ("⛔ Статус: заблокировано" if new_value else "↩️ Статус: выполнение возобновлено")
        keyboard = InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ Выполнено", callback_data=f"task_done:{task_id}")],
            [InlineKeyboardButton("↩️ Возобновить" if new_value else "⛔ Заблокировано", callback_data=f"task_block:{task_id}"),
             InlineKeyboardButton("📷 Фото результата", callback_data=f"task_proof:{task_id}")],
        ])
        if query.message.photo:
            await query.edit_message_caption(caption=current, reply_markup=keyboard)
        else:
            await query.edit_message_text(text=current, reply_markup=keyboard)
    except Exception:
        pass
    await refresh_task_progress(context, task_id)


async def task_proof_prompt(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    task_id = int(query.data.partition(":")[2])
    with db_connection() as db:
        row = db.execute("SELECT assignee_user_id FROM tasks WHERE id=?", (task_id,)).fetchone()
    if not row or row[0] != user.id:
        await query.answer("Фото результата может приложить только исполнитель.", show_alert=True)
        return
    clear_input_flow(context)
    context.user_data["task_proof_id"] = task_id
    await query.answer()
    try:
        await context.bot.send_message(chat_id=user.id, text=f"Пришлите фото результата для задания #{task_id} сюда, в личный чат.")
    except Exception:
        await query.answer("Сначала нажмите /start в личном чате с ботом.", show_alert=True)


async def save_task_proof(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, user = update.effective_message, update.effective_user
    task_id = context.user_data.get("task_proof_id")
    if not message or not user or not task_id or not message.photo or message.chat.type != "private":
        return
    file_id = message.photo[-1].file_id
    with db_connection() as db:
        recipient = db.execute("SELECT message_id FROM task_recipients WHERE task_id=? AND chat_id=? AND is_current=1", (task_id,user.id)).fetchone()
        task = db.execute("SELECT progress_chat_id, progress_message_id, assignee_user_id FROM tasks WHERE id=?", (task_id,)).fetchone()
        is_current_assignee = bool(recipient and task and task[2] == user.id)
        if is_current_assignee:
            db.execute("UPDATE task_recipients SET completion_photo_file_id=? WHERE task_id=? AND chat_id=? AND is_current=1", (file_id,task_id,user.id))
    if not is_current_assignee:
        context.user_data.pop("task_proof_id", None)
        await message.reply_text("Это задание уже переназначено или закрыто. Запрос фото отменён.")
        return
    if task and task[0] and recipient:
        try:
            destination = forum_destination("tasks")
            kwargs = {"chat_id": destination[0], "message_thread_id": destination[1]} if destination else {"chat_id": task[0]}
            await context.bot.send_photo(photo=file_id, caption=f"📷 Фото результата задания #{task_id}", **kwargs)
        except Exception:
            pass
    context.user_data.pop("task_proof_id", None)
    await message.reply_text(f"Фото результата задания #{task_id} добавлено.")


async def prompt_task_reassignment(update: Update, context: ContextTypes.DEFAULT_TYPE, task_id: int) -> None:
    message = update.effective_message
    if not message:
        return
    with db_connection() as db:
        exists = db.execute("SELECT 1 FROM tasks WHERE id=?", (task_id,)).fetchone()
        people = db.execute("SELECT e.user_id,e.full_name FROM employees e JOIN subscribers s ON s.chat_id=e.user_id "
                            "ORDER BY e.full_name COLLATE NOCASE").fetchall()
    if not exists:
        await message.reply_text("Задание не найдено.")
        return
    if not people:
        await message.reply_text("Нет активных сотрудников для переназначения задания.")
        return
    context.user_data["reassign_task_id"] = task_id
    await message.reply_text("Выберите нового исполнителя:", reply_markup=InlineKeyboardMarkup(
        [[InlineKeyboardButton(name, callback_data=f"reassign_to:{uid}")] for uid,name in people]))


async def reassign_task(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, user, chat = update.effective_message, update.effective_user, update.effective_chat
    if not message or not user or not chat or chat.type != "private":
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await message.reply_text("Переназначать задания может администратор.")
        return
    if not (context.args or []) or not context.args[0].isdigit():
        await message.reply_text("Формат: /reassign НОМЕР_ЗАДАНИЯ")
        return
    await prompt_task_reassignment(update, context, int(context.args[0]))


async def set_task_assignee(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    task_id = context.user_data.get("reassign_task_id")
    if not query or not query.data or not user or not task_id:
        if query:
            await query.answer("Запрос переназначения истёк.", show_alert=True)
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Только администратор может переназначить задание.", show_alert=True)
        return
    try:
        new_id = int(query.data.partition(":")[2])
    except ValueError:
        await query.answer("Не удалось определить сотрудника.", show_alert=True)
        return
    with db_connection() as db:
        name_row = db.execute("SELECT e.full_name FROM employees e JOIN subscribers s ON s.chat_id=e.user_id WHERE e.user_id=?", (new_id,)).fetchone()
        task = db.execute("SELECT description,photo_file_id,priority,due_start_at,due_at,location,assignee_user_id FROM tasks WHERE id=?", (task_id,)).fetchone()
        old_row = db.execute("SELECT chat_id,message_id,has_photo,message_chat_id,message_thread_id FROM task_recipients "
                             "WHERE task_id=? AND is_current=1 LIMIT 1", (task_id,)).fetchone()
    if not task:
        await query.answer("Задание не найдено.", show_alert=True)
        context.user_data.pop("reassign_task_id", None)
        return
    if not name_row:
        await query.answer("Сотрудник не зарегистрирован или не активировал бота.", show_alert=True)
        return
    if task[6] == new_id:
        await query.answer("Это уже назначенный исполнитель.", show_alert=True)
        return

    priorities = {"urgent": "Срочно", "high": "Высокий", "normal": "Обычный", "low": "Низкий"}
    details = f"\nПриоритет: {priorities.get(task[2], 'Обычный')}"
    if task[4]:
        start_dt = datetime.fromisoformat(task[3]).astimezone(LOCAL_TZ) if task[3] else datetime.fromisoformat(task[4]).astimezone(LOCAL_TZ)
        end_dt = datetime.fromisoformat(task[4]).astimezone(LOCAL_TZ)
        details += f"\nВыполнить: {start_dt:%d.%m} · {start_dt:%H:%M}–{end_dt:%H:%M}"
    if task[5]:
        details += f"\nЗона/заказ: {task[5]}"
    post_text = f"📋 ЗАДАНИЕ #{task_id}!\n\n{task[0]}\n\nИсполнитель: {name_row[0]}{details}\nСтатус: ⏳ Ожидает выполнения"
    markup = InlineKeyboardMarkup([[InlineKeyboardButton("🟡 В процессе", callback_data=f"task_progress:{task_id}")],
        [InlineKeyboardButton("⛔ Заблокировано", callback_data=f"task_block:{task_id}"),
         InlineKeyboardButton("📷 Фото результата", callback_data=f"task_proof:{task_id}")]])
    destination = forum_destination("tasks")
    message_id = None
    has_photo_caption = bool(task[1] and len(post_text) <= 850)
    message_chat_id = None
    message_thread_id = None
    is_existing_forum_post = bool(destination and old_row and
                                  (old_row[3] == destination[0] or old_row[3] is None))
    try:
        if is_existing_forum_post:
            try:
                if old_row[2]:
                    edited = await context.bot.edit_message_caption(chat_id=destination[0], message_id=old_row[1],
                        caption=post_text, reply_markup=markup)
                else:
                    edited = await context.bot.edit_message_text(chat_id=destination[0], message_id=old_row[1],
                        text=post_text, reply_markup=markup)
                message_id = edited.message_id if edited else old_row[1]
                has_photo_caption = bool(old_row[2])
                message_chat_id, message_thread_id = destination
            except Exception:
                replacement = await context.bot.send_message(chat_id=destination[0], message_thread_id=destination[1],
                    text=post_text, reply_markup=markup)
                message_id = replacement.message_id
                has_photo_caption = False
                message_chat_id, message_thread_id = destination
        elif destination:
            if task[1] and has_photo_caption:
                sent = await context.bot.send_photo(chat_id=destination[0], message_thread_id=destination[1],
                    photo=task[1], caption=post_text, reply_markup=markup)
            else:
                if task[1]:
                    await context.bot.send_photo(chat_id=destination[0], message_thread_id=destination[1], photo=task[1])
                sent = await context.bot.send_message(chat_id=destination[0], message_thread_id=destination[1],
                    text=post_text, reply_markup=markup)
            message_id = sent.message_id
            message_chat_id, message_thread_id = destination
        else:
            if task[1] and has_photo_caption:
                sent = await context.bot.send_photo(chat_id=new_id, photo=task[1], caption=post_text, reply_markup=markup)
            else:
                if task[1]:
                    await context.bot.send_photo(chat_id=new_id, photo=task[1], disable_notification=True)
                sent = await context.bot.send_message(chat_id=new_id, text=post_text, reply_markup=markup)
            message_id = sent.message_id
            message_chat_id = new_id
    except Exception as exc:
        log.exception("Не удалось доставить переназначенное задание %s", task_id)
        await query.answer(f"Не удалось доставить задание ({type(exc).__name__}).", show_alert=True)
        return

    with db_connection() as db:
        db.execute("UPDATE task_recipients SET is_current=0 WHERE task_id=? AND is_current=1", (task_id,))
        db.execute("INSERT INTO task_recipients(task_id,chat_id,message_chat_id,message_thread_id,message_id,has_photo,is_current) "
                   "VALUES(?,?,?,?,?,?,1) ON CONFLICT(task_id,chat_id) DO UPDATE SET "
                   "message_chat_id=excluded.message_chat_id,message_thread_id=excluded.message_thread_id,"
                   "message_id=excluded.message_id,has_photo=excluded.has_photo,"
                   "completed=0,completed_by=NULL,completed_at=NULL,in_progress=0,started_by=NULL,started_at=NULL,"
                   "duration_seconds=NULL,blocked=0,blocked_reason=NULL,completion_photo_file_id=NULL,is_current=1",
                   (task_id,new_id,message_chat_id,message_thread_id,message_id,int(has_photo_caption)))
        db.execute("UPDATE tasks SET assignee_user_id=? WHERE id=?", (new_id,task_id))
    context.user_data.pop("reassign_task_id", None)
    await query.answer("Исполнитель изменён.")
    await query.edit_message_text(f"Задание #{task_id} переназначено: {name_row[0]}.")
    try:
        await context.bot.send_message(chat_id=new_id, text=f"📋 Вам назначено задание #{task_id}. Откройте тему «Задания» и нажмите «В процессе».")
    except Exception as exc:
        log.info("Не удалось отправить личное уведомление о переназначении %s (%s)", task_id, type(exc).__name__)
    await refresh_task_progress(context, task_id)


def attendance_keyboard(user_id: int, work_date: str | None = None) -> InlineKeyboardMarkup:
    work_date = work_date or datetime.now(LOCAL_TZ).date().isoformat()
    with db_connection() as db:
        row = db.execute("SELECT arrival_at,departure_at,break_started_at FROM attendance WHERE work_date=? AND user_id=?",
                         (work_date,user_id)).fetchone()
    if not row or not row[0]:
        buttons = [
            [InlineKeyboardButton("Начать смену · 07:00–16:00", callback_data="attendance:in:07")],
            [InlineKeyboardButton("Начать смену · 10:00–19:00", callback_data="attendance:in:10")],
            [InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")],
        ]
    elif row[1]:
        buttons = [[InlineKeyboardButton("📊 Моя статистика", callback_data="menu:mywork")],
                   [InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")]]
    else:
        pause_button = InlineKeyboardButton(
            "↩️ Вернуться с перерыва" if row[2] else "🍽 Начать перерыв",
            callback_data="attendance:break:end" if row[2] else "attendance:break:start",
        )
        buttons = [[pause_button], [InlineKeyboardButton("Завершить смену", callback_data="attendance:out")]]
        buttons.append([InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")])
    return InlineKeyboardMarkup(buttons)


def location_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [[KeyboardButton("📍 Отправить геолокацию", request_location=True)]],
        resize_keyboard=True,
        one_time_keyboard=True,
        input_field_placeholder="Поделитесь текущим местоположением",
    )


def telegram_signature(user) -> str:
    return f"@{user.username}" if user.username else f"Telegram ID {user.id}"


async def show_attendance(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if chat.type != "private":
        await message.reply_text("Для личной отметки откройте бота в личном чате и отправьте /attendance.")
        return
    if not employee_name(user.id):
        await message.reply_text("Сначала отправьте /start и зарегистрируйте ФИО.")
        return

    today = datetime.now(LOCAL_TZ).date().isoformat()
    with db_connection() as db:
        row = db.execute(
            "SELECT arrival_at, departure_at, shift_code, break_started_at, break_minutes, worked_minutes, "
            "workday_units, overtime_minutes, review_required FROM attendance WHERE work_date = ? AND user_id = ?",
            (today, user.id),
        ).fetchone()
    status = "Отметок за сегодня пока нет."
    if row and row[0]:
        shift = {"07": "07:00–16:00", "10": "10:00–19:00"}.get(row[2], "смена")
        status = f"Смена {shift} · приход: {datetime.fromisoformat(row[0]).strftime('%H:%M')}"
        if row[1]:
            status += (f" · уход: {datetime.fromisoformat(row[1]).strftime('%H:%M')}"
                       f" · отработано: {(row[5] or 0) / 60:g} ч · {row[6] or 0:g} раб. дн.")
            if row[8]:
                status += " · требуется проверка руководителя"
        else:
            status += " · уход ещё не отмечен"
        if row[3]:
            status += " · перерыв сейчас"
        elif row[4]:
            status += f" · перерыв: {row[4]} мин"
    prompt = "\n\nВыберите действие:" if not row or not row[1] else "\n\nНа сегодня все отметки сделаны."
    await message.reply_text(
        f"⏱ УЧЁТ РАБОЧЕГО ВРЕМЕНИ\n{today}\n\n{status}{prompt}",
        reply_markup=attendance_keyboard(user.id, today),
    )


async def attendance_action(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    user = update.effective_user
    if query is None or query.message is None or user is None or not query.data:
        return
    match = re.fullmatch(r"attendance:(in(?::(07|10))?|out|break:(?:start|end))", query.data)
    if not match:
        return
    if query.message.chat.type != "private":
        await query.answer("Откройте личный чат с ботом, чтобы отметить время.", show_alert=True)
        return
    registered_name = employee_name(user.id)
    if not registered_name:
        await query.answer("Сначала отправьте /start и зарегистрируйте ФИО.", show_alert=True)
        return

    now = datetime.now(LOCAL_TZ)
    stamp = now.isoformat(timespec="minutes")
    today = now.date().isoformat()
    actor = telegram_signature(user)
    name = registered_name
    action = match.group(1).partition(":")[0]
    shift_code = match.group(2)
    if query.data == "attendance:break:start":
        with db_connection() as db:
            row = db.execute("SELECT arrival_at, departure_at, break_started_at FROM attendance "
                             "WHERE work_date = ? AND user_id = ?", (today, user.id)).fetchone()
            if not row or not row[0] or row[1]:
                notice = "Сначала начните открытую смену."
            elif row[2]:
                notice = "Перерыв уже отмечен как начатый."
            else:
                db.execute("UPDATE attendance SET break_started_at = ? WHERE work_date = ? AND user_id = ?",
                           (stamp, today, user.id))
                notice = f"Перерыв начат в {now:%H:%M}. Нажмите «Вернуться» после обеда."
        await query.answer()
        await query.edit_message_text(f"{notice}\n\nУчёт времени:", reply_markup=attendance_keyboard(user.id, today))
        return
    if query.data == "attendance:break:end":
        with db_connection() as db:
            row = db.execute("SELECT break_started_at FROM attendance WHERE work_date = ? AND user_id = ?",
                             (today, user.id)).fetchone()
            if not row or not row[0]:
                notice = "Не найден начатый перерыв."
            else:
                pause_start = datetime.fromisoformat(row[0]).astimezone(timezone.utc)
                minutes = max(0, int((now.astimezone(timezone.utc) - pause_start).total_seconds() // 60))
                db.execute("UPDATE attendance SET break_started_at = NULL, break_minutes = break_minutes + ? "
                           "WHERE work_date = ? AND user_id = ?", (minutes, today, user.id))
                notice = f"Перерыв завершён. Учтено {minutes} мин."
        await query.answer()
        await query.edit_message_text(f"{notice}\n\nУчёт времени:", reply_markup=attendance_keyboard(user.id, today))
        return
    if action == "in":
        clear_input_flow(context)
        if shift_code is None:
            shift_code = "07" if now.hour < 9 else "10"
        with db_connection() as db:
            existing = db.execute("SELECT arrival_at FROM attendance WHERE work_date=? AND user_id=?", (today,user.id)).fetchone()
        if existing and existing[0]:
            await query.answer("Приход уже отмечен сегодня.", show_alert=True)
            return
        context.user_data["pending_attendance_action"] = {"action":"arrival", "work_date":today, "shift_code":shift_code}
        await query.answer()
        await query.edit_message_text("⏱ Отметка прихода ожидает геолокацию.")
        await query.message.reply_text("Для подтверждения прихода отправьте геолокацию из текущего места:",
                                       reply_markup=location_keyboard())
        return
    if action == "out":
        clear_input_flow(context)
        yesterday = (now.date() - timedelta(days=1)).isoformat()
        with db_connection() as db:
            active = db.execute("SELECT work_date FROM attendance WHERE user_id=? AND work_date>=? "
                                 "AND arrival_at IS NOT NULL AND departure_at IS NULL ORDER BY work_date DESC LIMIT 1",
                                 (user.id,yesterday)).fetchone()
        if not active:
            await query.answer("Открытая смена не найдена.", show_alert=True)
            return
        context.user_data["pending_attendance_action"] = {"action":"departure", "work_date":active[0]}
        await query.answer()
        await query.edit_message_text("⏱ Отметка ухода ожидает геолокацию.")
        await query.message.reply_text("Для подтверждения ухода отправьте геолокацию из текущего места:",
                                       reply_markup=location_keyboard())
        return


async def collect_attendance_location(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    pending = context.user_data.get("pending_attendance_action")
    if not message or not chat or not user or chat.type != "private" or not message.location or not pending:
        return
    action = pending.get("action")
    work_date = pending.get("work_date")
    registered_name = employee_name(user.id)
    if action not in ("arrival", "departure") or not work_date or not registered_name:
        context.user_data.pop("pending_attendance_action", None)
        await message.reply_text("Не удалось сопоставить геолокацию с отметкой. Откройте «Учёт времени» и начните заново.",
                                 reply_markup=ReplyKeyboardRemove())
        return

    now = datetime.now(LOCAL_TZ)
    stamp = now.isoformat(timespec="minutes")
    actor = telegram_signature(user)
    lat, lon = message.location.latitude, message.location.longitude
    notice = ""
    needs_review = False
    with db_connection() as db:
        if action == "arrival":
            existing = db.execute("SELECT arrival_at FROM attendance WHERE work_date=? AND user_id=?",
                                  (work_date, user.id)).fetchone()
            if existing and existing[0]:
                notice = f"Приход уже отмечен в {datetime.fromisoformat(existing[0]):%H:%M}. Новая отметка не создана."
            else:
                shift_code = pending.get("shift_code") or ("07" if now.hour < 9 else "10")
                db.execute(
                    "INSERT INTO attendance(work_date,user_id,employee_name,shift_code,arrival_at,arrival_actor,arrival_lat,arrival_lon) "
                    "VALUES(?,?,?,?,?,?,?,?) ON CONFLICT(work_date,user_id) DO UPDATE SET "
                    "employee_name=excluded.employee_name,shift_code=excluded.shift_code,arrival_at=excluded.arrival_at,"
                    "arrival_actor=excluded.arrival_actor,arrival_lat=excluded.arrival_lat,arrival_lon=excluded.arrival_lon",
                    (work_date, user.id, registered_name, shift_code, stamp, actor, lat, lon),
                )
                end_time = "16:00" if shift_code == "07" else "19:00"
                notice = f"🟢 Приход отмечен в {now:%H:%M} · смена {shift_code}:00–{end_time} · {registered_name}. Геолокация сохранена."
        else:
            row = db.execute("SELECT arrival_at,break_started_at,break_minutes FROM attendance "
                             "WHERE work_date=? AND user_id=? AND departure_at IS NULL",
                             (work_date, user.id)).fetchone()
            if not row or not row[0]:
                notice = "Открытая смена не найдена. Уход не записан."
            else:
                if row[1]:
                    pause_start = datetime.fromisoformat(row[1]).astimezone(timezone.utc)
                    extra = max(0, int((now.astimezone(timezone.utc) - pause_start).total_seconds() // 60))
                    total_break = (row[2] or 0) + extra
                else:
                    total_break = row[2] or 0
                elapsed = max(0, int((now.astimezone(timezone.utc) - datetime.fromisoformat(row[0]).astimezone(timezone.utc)).total_seconds() // 60))
                worked = max(0, elapsed - total_break)
                overtime = max(0, worked - 480)
                needs_review = total_break == 0
                db.execute(
                    "UPDATE attendance SET departure_at=?,departure_actor=?,departure_lat=?,departure_lon=?,employee_name=?,"
                    "break_started_at=NULL,break_minutes=?,worked_minutes=?,workday_units=?,overtime_minutes=?,review_required=? "
                    "WHERE work_date=? AND user_id=? AND departure_at IS NULL",
                    (stamp, actor, lat, lon, registered_name, total_break, worked, round(worked / 480, 4),
                     overtime, int(needs_review), work_date, user.id),
                )
                review_text = " Перерыв не отмечен — запись отправлена руководителю на проверку." if needs_review else ""
                notice = f"🔴 Уход отмечен в {now:%H:%M} · {registered_name}.\nОтработано: {worked / 60:g} ч ({worked / 480:g} раб. дн.), переработка: {overtime / 60:g} ч. Геолокация сохранена.{review_text}"

    context.user_data.pop("pending_attendance_action", None)
    await message.reply_text("Геолокация получена.", reply_markup=ReplyKeyboardRemove())
    await message.reply_text(notice, reply_markup=attendance_keyboard(user.id, work_date))
    if needs_review:
        review_keyboard = InlineKeyboardMarkup([[InlineKeyboardButton("Одобрить табель", callback_data=f"attendance_record_review:{work_date}:{user.id}")]])
        for admin_id in context.application.bot_data.get("admin_ids", set()):
            try:
                await context.bot.send_message(chat_id=admin_id,
                    text=f"Проверка табеля: {registered_name}, {work_date}. Перерыв не отмечен; запись ожидает проверки.",
                    reply_markup=review_keyboard)
            except Exception:
                log.exception("Не удалось отправить запрос проверки табеля администратору %s", admin_id)


async def approve_attendance_record(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Только руководитель может подтвердить запись.", show_alert=True)
        return
    _, work_date, raw_user_id = query.data.split(":")
    employee_id = int(raw_user_id)
    with db_connection() as db:
        row = db.execute("SELECT worked_minutes,overtime_minutes,review_required FROM attendance WHERE work_date=? AND user_id=?",
                         (work_date,employee_id)).fetchone()
        if not row or not row[2]:
            await query.answer("Запись уже проверена.", show_alert=True)
            return
        db.execute("UPDATE attendance SET review_required=0,approved_by=?,approved_at=CURRENT_TIMESTAMP WHERE work_date=? AND user_id=?",
                   (user.id,work_date,employee_id))
        db.execute("INSERT INTO attendance_audit(work_date,user_id,changed_by,change_type,before_data,after_data,reason) VALUES(?,?,?,?,?,?,?)",
                   (work_date,employee_id,user.id,"approved_unrecorded_break",str(row),str((row[0],row[1],0)),"Руководитель одобрил запись без отметки перерыва"))
    await query.answer("Запись подтверждена.")
    await query.edit_message_reply_markup(reply_markup=None)
    try:
        await context.bot.send_message(chat_id=employee_id, text=f"Запись табеля за {work_date} проверена руководителем; расчёт переработки подтверждён.")
    except Exception:
        pass


async def show_attendance_reviews(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, user, chat = update.effective_message, update.effective_user, update.effective_chat
    if not message or not user or not chat or chat.type != "private":
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await message.reply_text("Раздел доступен только администратору.")
        return
    with db_connection() as db:
        rows = db.execute("SELECT work_date,user_id,employee_name,worked_minutes,overtime_minutes FROM attendance "
                          "WHERE review_required=1 ORDER BY work_date DESC LIMIT 25").fetchall()
    if not rows:
        await message.reply_text("✅ Записей, ожидающих проверки, нет.", reply_markup=InlineKeyboardMarkup(
            [[InlineKeyboardButton("← Админ-панель", callback_data="admin:home")]]))
        return
    buttons = []
    lines = ["✅ ПРОВЕРКА ТАБЕЛЯ", "Записи без отмеченного перерыва:"]
    for work_date,user_id,name,worked,overtime in rows:
        lines.append(f"• {work_date} · {name} · {(worked or 0)/60:g} ч · переработка ждёт подтверждения")
        buttons.append([InlineKeyboardButton(f"Одобрить · {name[:22]} · {work_date[5:]}",
                                             callback_data=f"attendance_record_review:{work_date}:{user_id}")])
    buttons.append([InlineKeyboardButton("← Админ-панель", callback_data="admin:home")])
    await message.reply_text("\n".join(lines), reply_markup=InlineKeyboardMarkup(buttons))


async def add_attendance_note(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if chat.type != "private":
        await message.reply_text("Примечания к учёту времени отправляйте боту в личном чате.")
        return
    registered_name = employee_name(user.id)
    if not registered_name:
        await message.reply_text("Сначала отправьте /start и зарегистрируйте ФИО.")
        return
    note = " ".join(context.args or []).strip() or context.user_data.pop("pending_note_text", "").strip()
    if not note:
        await message.reply_text("Добавьте текст после команды, например: /note Отпустили на 2 часа.")
        return
    today = datetime.now(LOCAL_TZ).date().isoformat()
    name = registered_name
    with db_connection() as db:
        db.execute(
            "INSERT INTO attendance(work_date, user_id, employee_name, notes) VALUES (?, ?, ?, ?) "
            "ON CONFLICT(work_date, user_id) DO UPDATE SET employee_name = excluded.employee_name, "
            "notes = CASE WHEN attendance.notes = '' THEN excluded.notes "
            "ELSE attendance.notes || char(10) || excluded.notes END",
            (today, user.id, name, note[:1000]),
        )
    await message.reply_text("Примечание добавлено к сегодняшней записи.")


async def request_attendance_correction(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or not user or chat.type != "private":
        return
    if not employee_name(user.id):
        await message.reply_text("Сначала зарегистрируйте ФИО через /start.")
        return
    # /fix YYYY-MM-DD HH:MM HH:MM BREAK_MIN причина
    correction_text = " ".join(context.args or []).strip() or context.user_data.pop("pending_fix_text", "").strip()
    match = re.fullmatch(r"(\d{4}-\d{2}-\d{2})\s+(\d\d:\d\d)\s+(\d\d:\d\d)\s+(\d{1,3})\s+(.+)",
                         correction_text)
    if not match:
        await message.reply_text("Формат: /fix ГГГГ-ММ-ДД ПРИХОД УХОД МИНУТЫ_ОБЕДА причина\nНапример: /fix 2026-11-15 07:05 16:10 60 забыл отметить уход")
        return
    work_date, arrival_time, departure_time, break_minutes, reason = match.groups()
    try:
        date.fromisoformat(work_date)
        arrival = datetime.strptime(f"{work_date} {arrival_time}", "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ).isoformat(timespec="minutes")
        departure = datetime.strptime(f"{work_date} {departure_time}", "%Y-%m-%d %H:%M").replace(tzinfo=LOCAL_TZ).isoformat(timespec="minutes")
        if datetime.fromisoformat(departure) <= datetime.fromisoformat(arrival) or int(break_minutes) > 360:
            raise ValueError
    except ValueError:
        await message.reply_text("Проверьте дату, время и длительность перерыва.")
        return
    with db_connection() as db:
        cur = db.execute("INSERT INTO attendance_corrections(work_date,user_id,requested_by,arrival_at,departure_at,break_minutes,reason) "
                         "VALUES(?,?,?,?,?,?,?)", (work_date,user.id,user.id,arrival,departure,int(break_minutes),reason[:500]))
        correction_id = cur.lastrowid
    keyboard = InlineKeyboardMarkup([[InlineKeyboardButton("✅ Одобрить", callback_data=f"attendance_review:approve:{correction_id}"),
                                      InlineKeyboardButton("❌ Отклонить", callback_data=f"attendance_review:reject:{correction_id}")]])
    admins = context.application.bot_data.get("admin_ids", set())
    for admin_id in admins:
        try:
            await context.bot.send_message(chat_id=admin_id,
                text=f"Запрос исправления табеля #{correction_id}\nСотрудник: {employee_name(user.id)} (@{user.username or user.id})\n"
                     f"Дата: {work_date}, приход {arrival_time}, уход {departure_time}, перерыв {break_minutes} мин\nПричина: {reason}",
                reply_markup=keyboard)
        except Exception:
            pass
    await message.reply_text(f"Запрос исправления #{correction_id} отправлен руководителю на согласование.")


async def decide_attendance_correction(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query, user = update.callback_query, update.effective_user
    if not query or not query.data or not user:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await query.answer("Решение доступно только администратору.", show_alert=True)
        return
    _, decision, raw_id = query.data.split(":")
    correction_id = int(raw_id)
    with db_connection() as db:
        row = db.execute("SELECT work_date,user_id,arrival_at,departure_at,break_minutes,reason,status FROM attendance_corrections WHERE id=?",
                         (correction_id,)).fetchone()
        if not row or row[6] != "pending":
            await query.answer("Запрос уже обработан или не найден.", show_alert=True)
            return
        status = "approved" if decision == "approve" else "rejected"
        db.execute("UPDATE attendance_corrections SET status=?,decided_by=?,decided_at=CURRENT_TIMESTAMP WHERE id=?",
                   (status,user.id,correction_id))
        if status == "approved":
            begin = datetime.fromisoformat(row[2]).astimezone(timezone.utc)
            finish = datetime.fromisoformat(row[3]).astimezone(timezone.utc)
            worked = max(0, int((finish-begin).total_seconds()//60)-row[4])
            overtime = max(0, worked-480)
            before = db.execute("SELECT arrival_at,departure_at,worked_minutes,overtime_minutes FROM attendance WHERE work_date=? AND user_id=?",
                                (row[0],row[1])).fetchone()
            db.execute("INSERT INTO attendance(work_date,user_id,employee_name,arrival_at,arrival_actor,departure_at,departure_actor,shift_code,break_minutes,worked_minutes,workday_units,overtime_minutes,review_required,approved_by,approved_at) "
                       "VALUES(?,?,?,?,?,?,?,?,?,?,?, ?,0,?,CURRENT_TIMESTAMP) ON CONFLICT(work_date,user_id) DO UPDATE SET "
                       "arrival_at=excluded.arrival_at,arrival_actor=excluded.arrival_actor,departure_at=excluded.departure_at,"
                       "departure_actor=excluded.departure_actor,shift_code=excluded.shift_code,break_minutes=excluded.break_minutes,"
                       "worked_minutes=excluded.worked_minutes,workday_units=excluded.workday_units,overtime_minutes=excluded.overtime_minutes,"
                       "review_required=0,approved_by=excluded.approved_by,approved_at=CURRENT_TIMESTAMP",
                       (row[0],row[1],employee_name(row[1]) or "Сотрудник",row[2],f"исправление одобрено: {user.id}",row[3],f"исправление одобрено: {user.id}",
                        "07" if datetime.fromisoformat(row[2]).astimezone(LOCAL_TZ).hour < 9 else "10",row[4],worked,round(worked/480,4),overtime,user.id))
            db.execute("INSERT INTO attendance_audit(work_date,user_id,changed_by,change_type,before_data,after_data,reason) VALUES(?,?,?,?,?,?,?)",
                       (row[0],row[1],user.id,"approved_correction",str(before),str((row[2],row[3],worked,overtime)),row[5]))
    await query.answer("Запрос обработан.")
    await query.edit_message_reply_markup(reply_markup=None)
    try:
        await context.bot.send_message(chat_id=row[1], text=f"Запрос исправления табеля #{correction_id}: {'одобрен' if status == 'approved' else 'отклонён'}.")
    except Exception:
        pass


def export_period(args: list[str]) -> tuple[date, date]:
    today = datetime.now(LOCAL_TZ).date()
    if not args:
        start = today.replace(day=1)
        next_month = (start.replace(day=28) + timedelta(days=4)).replace(day=1)
        return start, next_month - timedelta(days=1)
    if len(args) == 1 and re.fullmatch(r"\d{4}-\d{2}", args[0]):
        start = date.fromisoformat(args[0] + "-01")
        next_month = (start.replace(day=28) + timedelta(days=4)).replace(day=1)
        return start, next_month - timedelta(days=1)
    if len(args) == 1 and re.fullmatch(r"\d{4}-\d{2}-\d{2}", args[0]):
        day = date.fromisoformat(args[0])
        return day, day
    if len(args) == 2:
        start, end = date.fromisoformat(args[0]), date.fromisoformat(args[1])
        if start <= end:
            return start, end
    raise ValueError("формат даты")


def excel_safe_text(value):
    """Store user-controlled text as literal spreadsheet text, never as a formula."""
    if not isinstance(value, str):
        return value
    probe = value.lstrip(" \t\r\n")
    if probe.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


async def show_my_work_summary(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if chat.type != "private":
        await message.reply_text("Команды доступны только в личном чате с ботом.")
        return
    name = employee_name(user.id)
    if not name:
        await message.reply_text("Сначала откройте личный чат с ботом, отправьте /start и зарегистрируйте ФИО.")
        return
    try:
        start, end = export_period(context.args or [])
    except (ValueError, OverflowError):
        await message.reply_text("Формат: /mywork, /mywork ГГГГ-ММ или /mywork ГГГГ-ММ-ДД ГГГГ-ММ-ДД")
        return

    with db_connection() as db:
        rows = db.execute(
            "SELECT arrival_at, departure_at, worked_minutes, overtime_minutes, review_required "
            "FROM attendance WHERE user_id = ? AND work_date BETWEEN ? AND ?",
            (user.id, start.isoformat(), end.isoformat()),
        ).fetchall()
    completed = 0
    open_shifts = 0
    overtime_minutes = 0
    worked_minutes_total = 0
    workday_units = 0.0
    pending_reviews = 0
    for arrival, departure, worked, overtime, review in rows:
        if not arrival:
            continue
        if not departure:
            open_shifts += 1
            continue
        completed += 1
        worked_minutes_total += worked or 0
        workday_units += (worked or 0) / 480
        if review:
            pending_reviews += 1
        else:
            overtime_minutes += overtime or 0

    overtime_hours = overtime_minutes / 60
    text = (
        f"📊 {name}, за {start:%d.%m.%Y}–{end:%d.%m.%Y}:\n"
        f"Закрытых смен: {completed}.\n"
        f"Фактически отработано: {worked_minutes_total / 60:g} ч ({workday_units:g} рабочих дней по 8 ч).\n"
        f"Подтверждённая переработка: {overtime_hours:g} ч."
    )
    if pending_reviews:
        text += f"\nЗаписей ожидают проверки руководителя: {pending_reviews}. Их переработка пока не включена."
    if open_shifts:
        text += f"\nНезакрытых смен: {open_shifts} (в итоги не включены)."
    await message.reply_text(text, reply_markup=InlineKeyboardMarkup([
        [InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")]
    ]))


async def show_my_tasks(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message, chat, user = update.effective_message, update.effective_chat, update.effective_user
    if not message or not chat or not user:
        return
    if chat.type != "private":
        await message.reply_text("Откройте личный чат с ботом, чтобы посмотреть свои задания.")
        return
    if not employee_name(user.id):
        await message.reply_text("Сначала зарегистрируйте ФИО через /start.")
        return
    with db_connection() as db:
        tasks = db.execute(
            "SELECT t.id,t.description,t.priority,t.due_start_at,t.due_at,t.location,r.in_progress,r.blocked,r.blocked_reason "
            "FROM tasks t JOIN task_recipients r ON r.task_id=t.id "
            "WHERE t.assignee_user_id=? AND r.chat_id=? AND r.completed=0 AND r.is_current=1 ORDER BY "
            "CASE t.priority WHEN 'urgent' THEN 0 WHEN 'high' THEN 1 WHEN 'normal' THEN 2 ELSE 3 END, t.created_at DESC",
            (user.id,user.id),
        ).fetchall()
    if not tasks:
        body = "✅ Открытых заданий нет."
    else:
        priority_labels = {"urgent":"🔴 Срочно", "high":"🟠 Высокий", "normal":"🟡 Обычный", "low":"🔵 Низкий"}
        cards = []
        for task_id, description, priority, due_start_at, due_at, location, in_progress, blocked, blocked_reason in tasks[:15]:
            status = "⛔ Заблокировано" if blocked else "🟡 В процессе" if in_progress else "⏳ Ожидает начала"
            details = [f"{priority_labels.get(priority, '🟡 Обычный')} · {status}"]
            if due_at:
                start_dt = datetime.fromisoformat(due_start_at).astimezone(LOCAL_TZ) if due_start_at else datetime.fromisoformat(due_at).astimezone(LOCAL_TZ)
                end_dt = datetime.fromisoformat(due_at).astimezone(LOCAL_TZ)
                details.append(f"Выполнить: {start_dt:%d.%m} · {start_dt:%H:%M}–{end_dt:%H:%M}")
            if location:
                details.append(f"Зона/заказ: {location}")
            if blocked_reason:
                details.append(f"Причина: {blocked_reason}")
            cards.append(f"📋 Задание #{task_id}\n{description}\n" + "\n".join(details))
        body = "\n\n──────────\n\n".join(cards)
        if len(tasks) > 15:
            body += f"\n\nПоказаны первые 15 из {len(tasks)} заданий."
    await message.reply_text(body, reply_markup=InlineKeyboardMarkup([
        [InlineKeyboardButton("🔄 Обновить", callback_data="menu:mytasks")],
        [InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")],
    ]))


async def answer_questions_topic(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    if message is None or chat is None or not message.text or chat.type != "private":
        return
    if any(context.user_data.get(key) for key in INPUT_FLOW_KEYS):
        return

    question = message.text.casefold()
    if any(word in question for word in ("переработ", "сверхуроч", "обед", "сколько часов")):
        answer = (
            "Учитываются фактические часы за вычетом отмеченного перерыва; 8 часов равны одному рабочему дню, "
            "всё сверх 8 часов — переработка. Если перерыв не отмечен, запись ждёт проверки руководителя. "
            "Личную сводку можно запросить "
            "командой /mywork в личном чате с ботом."
        )
    elif any(word in question for word in ("график", "расписан", "смен", "во сколько")):
        answer = "Есть две смены: 07:00–16:00 и 10:00–19:00. Откройте «Отметить смену», выберите график и отправьте текущую геолокацию при приходе и уходе."
    elif any(word in question for word in ("приход", "уход", "отмет", "attendance")):
        answer = "В личном меню нажмите «Отметить смену». Для прихода и ухода бот попросит отправить геолокацию с телефона; перерыв отмечается отдельными кнопками."
    elif any(word in question for word in ("фио", "имя", "фамили")):
        answer = "ФИО регистрируется при первом /start в личном чате с ботом. Исправить его можно командой /name там же."
    elif any(word in question for word in ("задан", "назнач", "исполнител", "в процессе", "выполнено", "срок", "приоритет")):
        answer = "Откройте «Мои задания» или тему «Задания». Кнопки позволяют начать, указать блокировку, приложить фото результата и завершить работу. Администратор создаёт задания из панели руководителя."
    elif any(word in question for word in ("заявк", "поломк", "недостач", "поврежден", "отгрузк", "безопасност")):
        answer = "Чтобы сообщить о проблеме, нажмите «Новая заявка» в личном меню. Выберите тип, опишите ситуацию, укажите зону или заказ и при необходимости приложите фото."
    elif any(word in question for word in ("тревог", "оповещ", "настрой")):
        answer = "Тревоги и отбой приходят в тему «Тревога» группы, рабочие сообщения, задания и заявки — в свои темы. Звуковые уведомления настраиваются в Telegram для соответствующей темы."
    else:
        answer = (
            "Пока не нашёл ответ в справке. Можно спросить про график, отметки времени, переработку, задания, заявки и тревоги. "
            "Личные данные и команды доступны только в личном чате с ботом."
        )

    await message.reply_text(answer, disable_web_page_preview=True)


async def show_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    if not message or not update.effective_chat or update.effective_chat.type != "private":
        if message:
            await message.reply_text("Справка доступна в личном чате с ботом.")
        return
    await message.reply_text(
        "📚 СПРАВКА\n"
        "• Рабочее время: отметьте приход и уход с геолокацией, отдельно фиксируйте перерыв.\n"
        "• Статистика показывает смены, часы и переработку за выбранный период.\n"
        "• В «Моих заданиях» доступны статусы, блокировка и фото результата.\n"
        "• О проблеме склада можно сообщить через форму с фото и местом.\n"
        "• Вопросы о правилах работы задайте сообщением в личном чате.\n\n"
        "Администратору доступны создание заданий, рабочие объявления, проверка табеля и выгрузка Excel через отдельную панель.",
        reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⌂ Главное меню", callback_data="menu:home")]]),
    )


async def export_attendance(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    chat = update.effective_chat
    user = update.effective_user
    if message is None or chat is None or user is None:
        return
    if user.id not in context.application.bot_data.get("admin_ids", set()):
        await message.reply_text("Выгрузка доступна только администратору бота.")
        return
    if chat.type != "private":
        await message.reply_text("Запросите Excel в личном чате с ботом.")
        return
    try:
        start, end = export_period(context.args or [])
    except (ValueError, OverflowError):
        await message.reply_text("Формат: /export, /export ГГГГ-ММ или /export ГГГГ-ММ-ДД ГГГГ-ММ-ДД")
        return

    with db_connection() as db:
        records = db.execute(
            "SELECT work_date, employee_name, shift_code, arrival_at, arrival_actor, departure_at, "
            "departure_actor, notes, break_minutes, worked_minutes, overtime_minutes, review_required, "
            "arrival_lat, arrival_lon, departure_lat, departure_lon "
            "FROM attendance WHERE work_date BETWEEN ? AND ? ORDER BY work_date, employee_name COLLATE NOCASE",
            (start.isoformat(), end.isoformat()),
        ).fetchall()
    if not records:
        await message.reply_text(f"За период {start:%d.%m.%Y}–{end:%d.%m.%Y} записей пока нет.")
        return

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Облік часу"
    sheet.merge_cells("A1:P1")
    sheet["A1"] = "Облік приходу та уходу працівників"
    sheet["A1"].font = Font(size=15, bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="17365D")
    sheet["A1"].alignment = Alignment(horizontal="center")
    sheet.merge_cells("A2:P2")
    sheet["A2"] = f"Період: {start:%d.%m.%Y} — {end:%d.%m.%Y}"
    sheet["A2"].alignment = Alignment(horizontal="center")
    headers = [
        "Дата",
        "ПІБ",
        "Зміна",
        "Час приходу",
        "Підтвердження приходу",
        "Час уходу",
        "Підтвердження уходу",
        "Робочі дні",
        "Переробка, год",
        "Підсумок зміни",
        "Примітки",
        "Перерва, хв",
        "Фактично, год",
        "Перевірка керівника",
        "Місце приходу",
        "Місце уходу",
    ]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    employee_totals: dict[str, list[int]] = {}
    total_workdays = 0.0
    total_overtime_minutes = 0
    total_worked_minutes = 0
    pending_review_count = 0
    for row_index, record in enumerate(records, start=4):
        (work_date, employee_name, shift_code, arrival, arrival_actor, departure, departure_actor, notes,
         break_minutes, worked, overtime_stored, review, arrival_lat, arrival_lon, departure_lat, departure_lon) = record
        sheet.cell(row=row_index, column=1, value=date.fromisoformat(work_date)).number_format = "dd.mm.yyyy"
        sheet.cell(row=row_index, column=2, value=excel_safe_text(employee_name))
        sheet.cell(row=row_index, column=3, value={"07": "07:00–16:00", "10": "10:00–19:00"}.get(shift_code, ""))
        for col, value in ((4, arrival), (6, departure)):
            cell = sheet.cell(row=row_index, column=col)
            if value:
                cell.value = datetime.fromisoformat(value).time().replace(tzinfo=None)
                cell.number_format = "hh:mm"
        sheet.cell(row=row_index, column=5, value=excel_safe_text(arrival_actor or ""))
        sheet.cell(row=row_index, column=7, value=excel_safe_text(departure_actor or ""))
        completed = bool(arrival and departure)
        worked = worked or 0
        overtime_minutes = 0 if review else (overtime_stored or 0)
        workdays = worked / 480 if completed else 0
        overtime_hours = overtime_minutes / 60
        sheet.cell(row=row_index, column=8, value=workdays)
        sheet.cell(row=row_index, column=9, value=overtime_hours).number_format = "0.##"
        if completed:
            total_workdays += workdays
            total_worked_minutes += worked
            total_overtime_minutes += overtime_minutes
            pending_review_count += int(bool(review))
            employee_totals.setdefault(employee_name, [0.0, 0, 0, 0])
            employee_totals[employee_name][0] += workdays
            employee_totals[employee_name][1] += overtime_minutes
            employee_totals[employee_name][2] += worked
            employee_totals[employee_name][3] += int(bool(review))
            summary = f"{worked / 60:g} год · {workdays:g} роб. дн."
            if review:
                summary += " · ожидает проверки"
            elif overtime_minutes:
                summary += f" · +{overtime_hours:g} год переработки"
        else:
            summary = "Зміна не закрита"
        sheet.cell(row=row_index, column=10, value=summary)
        sheet.cell(row=row_index, column=11, value=excel_safe_text(notes or ""))
        sheet.cell(row=row_index, column=12, value=break_minutes or 0)
        sheet.cell(row=row_index, column=13, value=worked / 60 if completed else "").number_format = "0.##"
        sheet.cell(row=row_index, column=14, value="Так" if review else ("Ні" if completed else "—"))
        for col, lat, lon in ((15, arrival_lat, arrival_lon), (16, departure_lat, departure_lon)):
            if lat is not None and lon is not None:
                cell = sheet.cell(row=row_index, column=col)
                cell.value = f'=HYPERLINK("https://maps.google.com/?q={lat},{lon}","Открыть карту")'
                cell.style = "Hyperlink"

    sheet.freeze_panes = "A4"
    data_end = sheet.max_row
    sheet.auto_filter.ref = f"A3:P{data_end}"
    attendance_table = Table(displayName="AttendanceRecords", ref=f"A3:P{data_end}")
    attendance_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    sheet.add_table(attendance_table)
    sheet.row_dimensions[3].height = 32
    widths = [13, 28, 16, 14, 25, 14, 25, 17, 16, 38, 40, 14, 16, 24, 20, 20]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in sheet.iter_rows(min_row=4, max_row=data_end, min_col=1, max_col=16):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    total_row = data_end + 2
    sheet.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=7)
    sheet.cell(row=total_row, column=1, value="ИТОГО ЗА ПЕРИОД")
    sheet.cell(row=total_row, column=8, value=total_workdays)
    sheet.cell(row=total_row, column=9, value=total_overtime_minutes / 60).number_format = "0.##"
    sheet.cell(row=total_row, column=10, value=f"{total_workdays:g} раб. дн. · {total_worked_minutes / 60:g} ч · {total_overtime_minutes / 60:g} ч подтверждённой переработки")
    sheet.cell(row=total_row, column=13, value=total_worked_minutes / 60).number_format = "0.##"
    sheet.cell(row=total_row, column=14, value=f"Ожидают проверки: {pending_review_count}")
    for cell in sheet[total_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[total_row].height = 30
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    summary_sheet = workbook.create_sheet("Підсумки")
    summary_sheet.append(["Підсумок за період", f"{start:%d.%m.%Y} — {end:%d.%m.%Y}"])
    summary_sheet.append(["Працівник", "Робочі дні (8 год)", "Підтверджена переробка, год", "Усього годин", "Очікує перевірки"])
    for cell in summary_sheet[2]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
    summary_sheet.cell(row=2, column=2, value="Рабочие дни (8 ч)")
    summary_sheet.cell(row=2, column=3, value="Переработка, часов")
    summary_sheet.cell(row=2, column=4, value="Всего часов")
    summary_sheet.cell(row=2, column=5, value="Проверка")
    for name, (days, minutes, worked_total, reviews) in sorted(employee_totals.items(), key=lambda item: item[0].casefold()):
        summary_sheet.append([excel_safe_text(name), days, minutes / 60, worked_total / 60, reviews])
        summary_sheet.cell(row=summary_sheet.max_row, column=3).number_format = "0.##"
    summary_sheet.append(["ИТОГО", total_workdays, total_overtime_minutes / 60, total_worked_minutes / 60, pending_review_count])
    if len(employee_totals) > 0:
        summary_table = Table(displayName="EmployeeTotals", ref=f"A2:E{summary_sheet.max_row - 1}")
        summary_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True,
            showFirstColumn=False, showLastColumn=False, showColumnStripes=False)
        summary_sheet.add_table(summary_table)
    for cell in summary_sheet[summary_sheet.max_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
    summary_sheet.cell(row=summary_sheet.max_row, column=3).number_format = "0.##"
    summary_sheet.freeze_panes = "A3"
    summary_sheet.column_dimensions["A"].width = 34
    summary_sheet.column_dimensions["B"].width = 24
    summary_sheet.column_dimensions["C"].width = 20
    summary_sheet.column_dimensions["D"].width = 18
    summary_sheet.column_dimensions["E"].width = 20

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = f"oblik_{start:%Y%m%d}_{end:%Y%m%d}.xlsx"
    await context.bot.send_document(
        chat_id=chat.id,
        document=InputFile(output, filename=filename),
        caption=f"Облік часу за {start:%d.%m.%Y}–{end:%d.%m.%Y}. Записей: {len(records)}.",
    )


async def ignore_group_commands(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.effective_message
    if message is None or message.chat.type == "private":
        return
    content = message.text or message.caption or ""
    if content.lstrip().startswith("/"):
        raise ApplicationHandlerStop


async def handle_application_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    error = context.error
    if isinstance(error, BadRequest) and "Query is too old" in str(error):
        log.debug("Ignored a callback button that expired before it was pressed")
        return
    log.error("Unhandled bot update error (%s)", type(error).__name__ if error else "unknown",
              exc_info=(type(error), error, error.__traceback__) if error else None)


async def authorize_user(client: TelegramClient) -> None:
    """Authorize a local user session via Telegram's QR flow without handling login codes."""
    await client.connect()
    if await client.is_user_authorized():
        return

    qr = await client.qr_login()
    while True:
        code = qrcode.QRCode(border=1)
        code.add_data(qr.url)
        code.make(fit=True)
        code.make_image(fill_color="black", back_color="white").save(QR_PATH)
        QR_PATH.chmod(0o600)
        print("QR входа сохранён в локальный файл telegram-login.png; отсканируйте его в Telegram → Настройки → Устройства → Подключить устройство")
        try:
            await qr.wait()
            QR_PATH.unlink(missing_ok=True)
            return
        except asyncio.TimeoutError:
            qr = await client.qr_login()
        except SessionPasswordNeededError:
            QR_PATH.unlink(missing_ok=True)
            while True:
                password = ask_local_password()
                if password is None:
                    raise RuntimeError("Вход отменён: не введён пароль двухэтапной проверки.")
                try:
                    await client.sign_in(password=password)
                    return
                except PasswordHashInvalidError:
                    continue


def ask_local_password() -> str | None:
    """Show a local masked prompt; never print or persist the password."""
    import tkinter as tk

    root = tk.Tk()
    root.title("Telegram: подтверждение входа")
    root.geometry("440x180")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    root.protocol("WM_DELETE_WINDOW", root.destroy)

    tk.Label(
        root,
        text="Telegram требует пароль двухэтапной проверки.\nВведите его локально; он не отправляется в чат.",
        justify="left",
        wraplength=400,
    ).pack(padx=18, pady=(18, 10), anchor="w")
    entry = tk.Entry(root, show="•", width=48)
    entry.pack(padx=18, pady=4, fill="x")
    result: dict[str, str] = {}

    def submit(_event=None) -> None:
        result["password"] = entry.get()
        root.destroy()

    actions = tk.Frame(root)
    actions.pack(padx=18, pady=12, anchor="e")
    tk.Button(actions, text="Продолжить", command=submit).pack(side="right")
    tk.Button(actions, text="Отмена", command=root.destroy).pack(side="right", padx=(0, 8))
    entry.bind("<Return>", submit)
    entry.focus_set()
    root.mainloop()
    return result.get("password")


def analyze_source_post(text: str) -> dict[str, str] | None:
    value = text.casefold().replace("ё", "е")
    clear = r"(?:відбій|отбой|відбій повітрян\w* небезпек\w*|відбій повітрян\w* тривог\w*|відбій тривог\w*|отбой воздушн\w* тревог\w*|тривог\w* скасован\w*|тревог\w* отменен\w*|небезпек\w* (?:немає|відсутн\w*)|загроз\w* немає|повітрян\w* тривог\w* скасован\w*)"
    level = r"(?:рівень|уровень).{0,35}(?:понижен|знижено|знизився).{0,25}(?:жовт|желт|зелен|зелён)|(?:рівень|уровень).{0,30}(?:зелений|зеленый)"
    alarm = r"(?:повітрян\w* тривог\w*|воздушн\w* тревог\w*|тривог\w*.{0,20}(?:оголошен|объявлен))"
    threat = r"(?:повітрян\w* небезпек\w*|ракетн\w* небезпек\w*|загроз\w* бпла|шахедн\w* небезпек\w*|бпла.{0,40}(?:курс|напрям)|дрон\w*.{0,40}(?:курс|напрям)|пуск\w* ракет|ракети? курсом|рівень.{0,25}(?:червон|підвищен)|уровень.{0,25}(?:красн|повышен))"
    if re.search(clear, value):
        status = "clear"
    elif re.search(level, value):
        status = "level"
    elif re.search(alarm, value):
        status = "alarm"
    elif re.search(threat, value):
        status = "threat"
    else:
        return None
    types: set[str] = set()
    if re.search(r"(?:ракет\w*|ракети|баліст\w*|баллист\w*)", value):
        types.add("ракетная")
    if re.search(r"(?:бпла|дрон\w*|шахед\w*|shahed|гер\w*ан\w*)", value):
        types.add("дроновая")
    if not types:
        types.add("не уточнена")
    return {"status": status, "location": extract_alert_location(text), "types": ",".join(sorted(types))}


def extract_alert_location(text: str) -> str:
    value = text.casefold()
    known = [
        (r"бориспільськ\w* район|бориспольск\w* район", "Бориспольском районе"),
        (r"броварськ\w* район|броварск\w* район", "Броварском районе"),
        (r"обухівськ\w* район|обуховск\w* район", "Обуховском районе"),
        (r"бучанськ\w* район|бучанск\w* район", "Бучанском районе"),
        (r"фастівськ\w* район|фастовск\w* район", "Фастовском районе"),
        (r"білоцерківськ\w* район|белоцерковск\w* район", "Белоцерковском районе"),
        (r"вишгородськ\w* район|вышгородск\w* район", "Вышгородском районе"),
        (r"фастів|фастов", "Фастове"), (r"бориспіл|борисполь", "Борисполе"),
        (r"бровар", "Броварах"), (r"боярк", "Боярке"), (r"ірпін|ирпен", "Ирпене"),
        (r"буча", "Буче"), (r"обух", "Обухове"), (r"вишгород|вышгород", "Вышгороде"),
        (r"біла церква|белая церковь", "Белой Церкви"),
    ]
    found = []
    for pattern, label in known[:7]:
        if re.search(pattern, value) and label not in found:
            found.append(label)
    if found:
        return ", ".join(found[:3])
    for pattern, label in known[7:]:
        if re.search(pattern, value) and label not in found:
            found.append(label)
        if len(found) >= 3:
            break
    if found:
        return ", ".join(found)
    if re.search(r"київськ\w* область|киевск\w* область|київщина|киевщина|київської області|киевской области", value):
        return "Киевской области"
    if re.search(r"київ|киев|столиц", value):
        return "городе Киеве"
    return "Киевской области"


def format_alert_notice(status: str, location: str, types: set[str], sources: list[str], first_seen: str,
                        last_seen: str, repeat_count: int) -> str:
    typed = sorted(types - {"не уточнена"})
    threat = "ракетная и дроновая" if len(typed) > 1 else (typed[0] if typed else "не уточнена")
    source_text = ", ".join(sources[:6]) + (f" и ещё {len(sources)-6}" if len(sources) > 6 else "")
    time_text = f"Первое сообщение: {first_seen}"
    if last_seen != first_seen:
        time_text += f" · последнее обновление: {last_seen}"
    repeats = f"\nОбъединено сообщений: {repeat_count + 1}." if repeat_count else ""
    if status == "clear":
        body = (f"✅ ОТБОЙ ВОЗДУШНОЙ ТРЕВОГИ\n\nВнимание, уважаемые сотрудники! В {location} передан отбой воздушной тревоги. "
                "Покидайте укрытие только после официального сообщения об отбое.")
    elif status == "level":
        body = (f"ℹ️ ОБНОВЛЕНИЕ УРОВНЯ ОПАСНОСТИ\n\nВнимание, уважаемые сотрудники! В {location} уровень опасности снижен. "
                "Это не обязательно означает полный отбой; следите за официальными сообщениями.")
    elif status == "threat":
        threat_text = (f"Возможны ракетная и дроновая угрозы. " if len(typed) > 1 else
                       f"Возможна {threat} угроза. " if typed else "Тип угрозы в сообщениях не уточнён. ")
        body = (f"⚠️ СООБЩЕНИЕ ОБ УГРОЗЕ\n\nВнимание, уважаемые сотрудники! Из {location} поступила информация об угрозе. "
                f"{threat_text}Пройдите в укрытие и следите за официальными сообщениями.")
    else:
        threat_text = (f"Возможны ракетная и дроновая угрозы. " if len(typed) > 1 else
                       f"Возможна {threat} угроза. " if typed else "Тип угрозы в сообщениях не уточнён. ")
        body = (f"🚨 ВОЗДУШНАЯ ТРЕВОГА\n\nВнимание, уважаемые сотрудники! В {location} объявлена воздушная тревога. "
                f"{threat_text}Немедленно пройдите в ближайшее укрытие и оставайтесь там до официального отбоя.")
    return f"{body}\n\nИсточники: {source_text}\n{time_text}{repeats}"


async def apply_clear_to_active_alert(bot, clear_location: str) -> None:
    """Close only the alert areas covered by the clear report; keep other areas active."""
    with db_connection() as db:
        active = db.execute(
            "SELECT status,location,threat_types,sources,first_seen,last_seen,chat_id,message_id,repeat_count "
            "FROM alert_events WHERE event_key='active_alarm'",
        ).fetchone()
    if not active:
        return
    if clear_location == "Киевской области":
        with db_connection() as db:
            db.execute("DELETE FROM alert_events WHERE event_key='active_alarm'")
        return
    active_locations = [part.strip() for part in re.split(r";\s*|,\s*", active[1]) if part.strip()]
    cleared = {part.strip() for part in clear_location.split(",") if part.strip()}
    remaining = [location for location in active_locations if location not in cleared]
    if len(remaining) == len(active_locations):
        return
    if not remaining:
        with db_connection() as db:
            db.execute("DELETE FROM alert_events WHERE event_key='active_alarm'")
        return
    location_text = "; ".join(remaining)
    with db_connection() as db:
        db.execute("UPDATE alert_events SET location=? WHERE event_key='active_alarm'", (location_text,))
    body = format_alert_notice(
        active[0] if active[0] in ("alarm", "threat") else "threat", location_text,
        set(filter(None, active[2].split(","))),
        list(filter(None, active[3].split("\n"))), active[4], active[5], active[8],
    )
    try:
        await bot.edit_message_text(
            chat_id=active[6], message_id=active[7], text=body,
            disable_web_page_preview=True,
        )
    except Exception as exc:
        log.warning("Не удалось обновить оставшиеся активные районы (%s)", type(exc).__name__)


def classify_source_post(text: str) -> str:
    analysis = analyze_source_post(text)
    return analysis["status"] if analysis else "updates"


def source_label(message) -> str:
    chat = getattr(message, "chat", None)
    title = getattr(chat, "title", None)
    username = getattr(chat, "username", None)
    if title and username:
        return f"{title} (@{username})"
    if title:
        return title
    if username:
        return "@" + username
    return "Telegram источник"


async def relay_message(client: TelegramClient, bot, message) -> None:
    """Create one consolidated staff notice for a shared alarm event across all sources."""
    started = time.perf_counter()
    recipients = subscriber_ids()
    clean = clean_message_text(message.message or "", message.entities)
    analysis = analyze_source_post(clean)
    source = source_label(message)
    source_time = message.date.astimezone(LOCAL_TZ).strftime("%d.%m %H:%M")
    media_kind = "photo" if message.photo else "video" if message.video else None

    if analysis:
        destination = forum_destination("alarm")
        targets = [destination] if destination else [(chat_id, None) for chat_id in recipients]
        if not targets:
            log.info("Нет получателей; тревожное сообщение пропущено")
            return

        event_key = "active_clear" if analysis["status"] == "clear" else "active_alarm"
        now = datetime.now(timezone.utc)
        async with _ALERT_RELAY_LOCK:
            with db_connection() as db:
                current = db.execute(
                    "SELECT status,location,threat_types,sources,first_seen,last_seen,expires_at,"
                    "chat_id,message_id,thread_id,repeat_count FROM alert_events WHERE event_key=?",
                    (event_key,),
                ).fetchone()
                if current and current[6] and datetime.fromisoformat(current[6]) <= now:
                    db.execute("DELETE FROM alert_events WHERE event_key=?", (event_key,))
                    current = None

            if current:
                old_types = set(filter(None, current[2].split(",")))
                old_types.discard("не уточнена")
                new_types = set(filter(None, analysis["types"].split(",")))
                new_types.discard("не уточнена")
                merged_types = old_types | new_types or {"не уточнена"}
                locations = [part.strip() for part in re.split(r";\s*|,\s*", current[1]) if part.strip()]
                for new_location in (part.strip() for part in analysis["location"].split(",")):
                    if new_location and new_location not in locations:
                        locations.append(new_location)
                merged_location = "; ".join(locations[:6])
                sources = list(filter(None, current[3].split("\n")))
                if not any(item.split(" (", 1)[0] == source for item in sources):
                    sources.append(f"{source} ({source_time})")
                repeat_count = current[10] + 1
                display_status = analysis["status"]
                if event_key == "active_alarm":
                    if "alarm" in (current[0], analysis["status"]):
                        display_status = "alarm"
                    elif "threat" in (current[0], analysis["status"]):
                        display_status = "threat"
                body = format_alert_notice(
                    display_status, merged_location, merged_types, sources,
                    current[4], source_time, repeat_count,
                )
                with db_connection() as db:
                    db.execute(
                        "UPDATE alert_events SET status=?,location=?,threat_types=?,sources=?,last_seen=?,repeat_count=? "
                        "WHERE event_key=?",
                        (display_status, merged_location, ",".join(sorted(merged_types)), "\n".join(sources),
                         source_time, repeat_count, event_key),
                    )
                try:
                    await bot.edit_message_text(
                        chat_id=current[7], message_id=current[8], text=body,
                        disable_web_page_preview=True,
                    )
                except Exception as exc:
                    log.warning("Не удалось обновить единое оповещение (%s)", type(exc).__name__)
                log.info("Повтор сообщения %s объединён в событие %s", message.id, event_key)
                return

            source_stamp = f"{source} ({source_time})"
            body = format_alert_notice(
                analysis["status"], analysis["location"], set(analysis["types"].split(",")),
                [source_stamp], source_time, source_time, 0,
            )
            posted = None
            for chat_id, thread_id in targets:
                posted = await bot.send_message(
                    chat_id=chat_id, text=body, disable_web_page_preview=True,
                    **({"message_thread_id": thread_id} if thread_id is not None else {}),
                )
                # Forum mode is the normal path and provides one persistent message to update.
                with db_connection() as db:
                    db.execute(
                        "INSERT OR REPLACE INTO alert_events(event_key,status,location,threat_types,sources,first_seen,last_seen,"
                        "expires_at,chat_id,message_id,thread_id,repeat_count) VALUES(?,?,?,?,?,?,?,?,?,?,?,0)",
                        (
                            event_key, analysis["status"], analysis["location"], analysis["types"], source_stamp,
                            source_time, source_time,
                            (now + timedelta(hours=4)).isoformat() if event_key == "active_alarm"
                            else (now + timedelta(minutes=30)).isoformat(),
                            posted.chat_id, posted.message_id, getattr(posted, "message_thread_id", None),
                        ),
                    )
            if event_key == "active_clear":
                await apply_clear_to_active_alert(bot, analysis["location"])
        log.info(
            "Сформировано единое оповещение %s за %.3f с; вложение источника опущено",
            event_key, time.perf_counter() - started,
        )
        return

    # Continue monitoring non-alert posts to detect a later alert/clear state, but keep them silent.
    log.debug("Публикация из %s не является тревогой/отбоем; в группу не отправляется", source)


async def main() -> None:
    load_dotenv(ROOT / ".env")
    init_db()
    for sensitive_path in (DB_PATH, SESSION_PATH.with_suffix(".session")):
        try:
            sensitive_path.chmod(0o600)
        except OSError:
            pass
    bot_token = env_required("BOT_TOKEN")
    api_id = int(env_required("TG_API_ID"))
    api_hash = env_required("TG_API_HASH")
    sources = [
        item.strip()
        for item in os.getenv("SOURCE_CHANNELS", "").split(",")
        if item.strip()
    ]
    if not sources:
        sources = [env_required("SOURCE_CHANNEL")]

    app = Application.builder().token(bot_token).build()
    app.add_error_handler(handle_application_error)
    app.add_handler(MessageHandler(filters.ALL, ignore_group_commands), group=-1)
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", show_help))
    app.add_handler(CommandHandler("menu", show_main_menu))
    app.add_handler(CommandHandler("cancel", cancel_current_flow))
    app.add_handler(CommandHandler("setupforum", setup_forum))
    app.add_handler(CommandHandler("name", change_employee_name))
    app.add_handler(CommandHandler("attendance", show_attendance))
    app.add_handler(CommandHandler("fix", request_attendance_correction))
    app.add_handler(CommandHandler("note", add_attendance_note))
    app.add_handler(CommandHandler("export", export_attendance))
    app.add_handler(CommandHandler("mywork", show_my_work_summary))
    app.add_handler(CommandHandler("mytasks", show_my_tasks))
    app.add_handler(CommandHandler(["work", "broadcast"], work_broadcast))
    app.add_handler(CommandHandler("task", create_task))
    app.add_handler(CommandHandler("reassign", reassign_task))
    app.add_handler(CommandHandler("issue", begin_issue))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, answer_questions_topic))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, collect_employee_name), group=1)
    app.add_handler(MessageHandler(filters.LOCATION, collect_attendance_location), group=1)
    app.add_handler(MessageHandler(filters.TEXT | filters.PHOTO, handle_issue_input), group=2)
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, collect_task_details), group=3)
    app.add_handler(MessageHandler(filters.PHOTO, create_task_with_photo))
    app.add_handler(MessageHandler(filters.PHOTO, save_task_proof), group=3)
    app.add_handler(MessageHandler(filters.PHOTO, collect_task_photo), group=4)
    app.add_handler(CallbackQueryHandler(attendance_action, pattern=r"^attendance:(?:in(?::(?:07|10))?|out|break:(?:start|end))$"))
    app.add_handler(CallbackQueryHandler(mark_task_done, pattern=r"^task_done:\d+$"))
    app.add_handler(CallbackQueryHandler(mark_task_in_progress, pattern=r"^task_progress:\d+$"))
    app.add_handler(CallbackQueryHandler(choose_task_assignee, pattern=r"^assign_task:(?:\d+|cancel)$"))
    app.add_handler(CallbackQueryHandler(choose_task_priority, pattern=r"^task_priority:(?:urgent|high|normal|low)$"))
    app.add_handler(CallbackQueryHandler(choose_task_day, pattern=r"^task_day:(?:\d{4}-\d{2}-\d{2}|none)$"))
    app.add_handler(CallbackQueryHandler(choose_task_time, pattern=r"^task_time:(?:\d{2}:\d{2}-\d{2}:\d{2}|custom)$"))
    app.add_handler(CallbackQueryHandler(set_task_assignee, pattern=r"^reassign_to:\d+$"))
    app.add_handler(CallbackQueryHandler(task_block_toggle, pattern=r"^task_block:\d+$"))
    app.add_handler(CallbackQueryHandler(task_proof_prompt, pattern=r"^task_proof:\d+$"))
    app.add_handler(CallbackQueryHandler(issue_type_selected, pattern=r"^issue_type:(?:damage|shortage|equipment|dispatch|safety|other|cancel)$"))
    app.add_handler(CallbackQueryHandler(assign_issue_prompt, pattern=r"^issue_assign:\d+$"))
    app.add_handler(CallbackQueryHandler(assign_issue, pattern=r"^issue_setassignee:\d+:\d+$"))
    app.add_handler(CallbackQueryHandler(update_issue_status, pattern=r"^issue_status:\d+:(?:working|closed):\d+$"))
    app.add_handler(CallbackQueryHandler(decide_attendance_correction, pattern=r"^attendance_review:(?:approve|reject):\d+$"))
    app.add_handler(CallbackQueryHandler(approve_attendance_record, pattern=r"^attendance_record_review:\d{4}-\d{2}-\d{2}:\d+$"))
    app.add_handler(CallbackQueryHandler(main_menu_action, pattern=r"^menu:(?:home|attendance|mywork|mytasks|issue|help|fix|note|profile|admin)$"))
    app.add_handler(CallbackQueryHandler(admin_menu_action, pattern=r"^admin:(?:home|task|work|export|reviews|issues|reassign|forum)$"))

    web_runner = None
    async with app:
        await app.initialize()
        await app.start()

        client = TelegramClient(str(SESSION_PATH), api_id, api_hash)
        try:
            await authorize_user(client)
            owner = await client.get_me()
            app.bot_data["admin_ids"] = configured_admin_ids() | ({owner.id} if owner else set())
            global GLOBAL_ADMIN_IDS
            GLOBAL_ADMIN_IDS = set(app.bot_data["admin_ids"])
            webapp_url = os.getenv("WEBAPP_URL", "").strip()
            if webapp_url:
                if not webapp_url.startswith("https://"):
                    raise RuntimeError("WEBAPP_URL должен начинаться с https://")
                await app.bot.set_chat_menu_button(
                    menu_button=MenuButtonWebApp(text="Рабочий кабинет", web_app=WebAppInfo(url=webapp_url))
                )
                log.info("Кнопка Mini App настроена: %s", webapp_url)
            if os.getenv("WEBAPP_API_ENABLED", "").strip().lower() in {"1", "true", "yes"} or os.getenv("PORT"):
                from miniapp_server import create_app as create_miniapp_app
                from aiohttp import web

                origins = {origin.strip().rstrip("/") for origin in os.getenv("WEBAPP_ORIGIN", "").split(",") if origin.strip()}
                origins.update({"http://localhost:5173", "http://127.0.0.1:5173"})
                web_app = create_miniapp_app(sys.modules[__name__], app.bot, bot_token, app.bot_data["admin_ids"], origins)
                web_runner = web.AppRunner(web_app)
                await web_runner.setup()
                port = int(os.getenv("PORT", os.getenv("WEBAPP_PORT", "8080")))
                await web.TCPSite(web_runner, "0.0.0.0", port).start()
                log.info("Mini App API готово принимать HTTPS-проксированные запросы на порту %s", port)
            await remove_questions_topic(app.bot)
            await remove_updates_topic(app.bot)
            await ensure_updates_topic(app.bot)
            await app.bot.set_my_commands(
                [
                    BotCommand("start", "Активировать рабочий кабинет"),
                    BotCommand("menu", "Открыть рабочий кабинет"),
                    BotCommand("help", "Справка и ответы"),
                    BotCommand("cancel", "Отменить текущий ввод"),
                ]
            )
            entities = []
            labels = []
            for source in sources:
                invite_match = re.search(r"t\.me/\+(\w+)", source)
                if invite_match:
                    invite = await client(CheckChatInviteRequest(invite_match.group(1)))
                    if not isinstance(invite, ChatInviteAlready):
                        raise RuntimeError(
                            "Аккаунт ещё не состоит в одном из частных каналов. "
                            "Вступите в него в Telegram и перезапустите программу."
                        )
                    entity = invite.chat
                    label = "частный канал"
                else:
                    entity = await client.get_entity(source)
                    label = source

                if getattr(entity, "left", False):
                    log.warning(
                        "Аккаунт не подписан на %s; для живых обновлений вступите в канал",
                        label,
                    )
                entities.append(entity)
                labels.append(label)

            log.info("Слушаю источники %s; получателей: %d", ", ".join(labels), len(subscriber_ids()))

            @client.on(events.NewMessage(chats=entities))
            async def on_new_message(event) -> None:
                await relay_message(client, app.bot, event.message)

            await app.updater.start_polling(allowed_updates=Update.ALL_TYPES)
            await client.run_until_disconnected()
        finally:
            await client.disconnect()
            if web_runner is not None:
                await web_runner.cleanup()
            QR_PATH.unlink(missing_ok=True)
            if app.updater.running:
                await app.updater.stop()
            await app.stop()
            await app.shutdown()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
