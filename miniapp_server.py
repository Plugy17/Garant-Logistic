"""Authenticated HTTP API used by the Telegram Mini App."""

from __future__ import annotations

import base64
from datetime import date, datetime, timedelta, timezone
import hashlib
import hmac
import json
import logging
from pathlib import Path
import re
import time
from urllib.parse import parse_qsl

from aiohttp import web
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile

log = logging.getLogger("miniapp")
MAX_INIT_AGE_SECONDS = 86_400
MAX_IMAGE_BYTES = 8 * 1024 * 1024
ISSUE_TRANSITIONS = {"assigned": {"working", "closed"}, "working": {"closed"}}


def validate_init_data(init_data: str, bot_token: str, now: int | None = None) -> dict:
    """Validate Telegram's signed initData; never trust user data sent by JS alone."""
    if not init_data or len(init_data) > 16_384:
        raise web.HTTPUnauthorized(text="Missing Telegram session")
    try:
        pairs = parse_qsl(init_data, keep_blank_values=True, strict_parsing=True)
        values = dict(pairs)
        if len(values) != len(pairs):
            raise ValueError("duplicate fields")
        supplied_hash = values.pop("hash")
        auth_date = int(values["auth_date"])
        user = json.loads(values["user"])
    except (ValueError, KeyError, TypeError, json.JSONDecodeError):
        raise web.HTTPUnauthorized(text="Invalid Telegram session")
    current = int(time.time()) if now is None else now
    if auth_date > current + 60 or current - auth_date > MAX_INIT_AGE_SECONDS:
        raise web.HTTPUnauthorized(text="Telegram session expired")
    check_string = "\n".join(f"{key}={value}" for key, value in sorted(values.items()))
    secret = hmac.new(b"WebAppData", bot_token.encode(), hashlib.sha256).digest()
    expected = hmac.new(secret, check_string.encode(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected, supplied_hash):
        raise web.HTTPUnauthorized(text="Invalid Telegram signature")
    if not isinstance(user, dict) or not isinstance(user.get("id"), int) or isinstance(user.get("id"), bool):
        raise web.HTTPUnauthorized(text="Telegram user is missing")
    return user


def _time(bot_module, value):
    if not value:
        return None
    try:
        return datetime.fromisoformat(value).astimezone(bot_module.LOCAL_TZ).isoformat(timespec="minutes")
    except (ValueError, TypeError):
        return None


def dashboard_data(bot_module, user: dict, admin_ids: set[int]) -> dict:
    user_id = user["id"]
    is_admin = user_id in admin_ids
    with bot_module.db_connection() as db:
        profile = db.execute("SELECT full_name,telegram_username FROM employees WHERE user_id=?", (user_id,)).fetchone()
        if not profile:
            return {"registered": False, "is_admin": is_admin, "user_id": user_id}
        now = datetime.now(bot_module.LOCAL_TZ)
        today = now.date().isoformat()
        attendance_row = db.execute(
            "SELECT arrival_at,departure_at,shift_code,break_started_at,break_minutes,worked_minutes,overtime_minutes,review_required "
            "FROM attendance WHERE work_date=? AND user_id=?", (today,user_id),
        ).fetchone()
        if attendance_row:
            state = "not_started" if not attendance_row[0] else "finished" if attendance_row[1] else "on_break" if attendance_row[3] else "working"
            attendance_today = {"state":state,"arrival":_time(bot_module,attendance_row[0]),"departure":_time(bot_module,attendance_row[1]),
                "shift":attendance_row[2],"break_started":_time(bot_module,attendance_row[3]),"break_minutes":attendance_row[4] or 0,
                "worked_minutes":attendance_row[5] or 0,"overtime_minutes":attendance_row[6] or 0,"review_required":bool(attendance_row[7])}
        else:
            attendance_today = {"state":"not_started","arrival":None,"departure":None,"shift":None,"break_started":None,
                "break_minutes":0,"worked_minutes":0,"overtime_minutes":0,"review_required":False}
        start=(now.date()-timedelta(days=6)).isoformat()
        week_rows=db.execute("SELECT work_date,worked_minutes,overtime_minutes,review_required,arrival_at,departure_at FROM attendance "
                             "WHERE user_id=? AND work_date BETWEEN ? AND ? ORDER BY work_date",(user_id,start,today)).fetchall()
        week_days={r[0]:{"hours":round((r[1] or 0)/60,2) if r[5] else 0,"overtime":round((r[2] or 0)/60,2) if r[5] and not r[3] else 0} for r in week_rows}
        closed=[r for r in week_rows if r[4] and r[5]]
        tasks_rows=db.execute(
            "SELECT t.id,t.description,t.priority,t.due_start_at,t.due_at,t.location,r.in_progress,r.blocked,r.blocked_reason,r.started_at,r.completed "
            "FROM tasks t JOIN task_recipients r ON r.task_id=t.id WHERE t.assignee_user_id=? AND r.chat_id=? AND r.is_current=1 "
            "ORDER BY r.completed,CASE t.priority WHEN 'urgent' THEN 0 WHEN 'high' THEN 1 WHEN 'normal' THEN 2 ELSE 3 END,t.created_at DESC LIMIT 30",
            (user_id,user_id),
        ).fetchall()
        if is_admin:
            issue_rows=db.execute("SELECT i.id,i.category,i.description,i.location,i.status,i.assignee_user_id,i.reporter_name,i.created_at,e.full_name "
                "FROM warehouse_issues i LEFT JOIN employees e ON e.user_id=i.assignee_user_id WHERE i.status!='closed' "
                "OR i.reporter_user_id=? OR i.assignee_user_id=? ORDER BY i.id DESC LIMIT 40",(user_id,user_id)).fetchall()
            staff_rows=db.execute("SELECT e.user_id,e.full_name,a.arrival_at,a.departure_at,a.shift_code,a.review_required "
                "FROM employees e LEFT JOIN attendance a ON a.user_id=e.user_id AND a.work_date=? ORDER BY e.full_name COLLATE NOCASE",
                (today,)).fetchall()
            review_rows=db.execute("SELECT work_date,user_id,employee_name,arrival_at,departure_at,worked_minutes,overtime_minutes FROM attendance "
                "WHERE review_required=1 ORDER BY work_date DESC,employee_name COLLATE NOCASE").fetchall()
            pending_reviews=len(review_rows)
        else:
            issue_rows=db.execute("SELECT i.id,i.category,i.description,i.location,i.status,i.assignee_user_id,i.reporter_name,i.created_at,e.full_name "
                "FROM warehouse_issues i LEFT JOIN employees e ON e.user_id=i.assignee_user_id WHERE i.reporter_user_id=? OR i.assignee_user_id=? "
                "ORDER BY i.id DESC LIMIT 20",(user_id,user_id)).fetchall()
            staff_rows=[]
            pending_reviews=0
            review_rows=[]
        alert_row=db.execute("SELECT event_key,status,location,threat_types,sources,last_seen,expires_at FROM alert_events "
            "WHERE event_key IN ('active_alarm','active_clear') ORDER BY last_seen DESC LIMIT 1").fetchone()
        if alert_row and alert_row[6] and datetime.fromisoformat(alert_row[6])<=datetime.now(timezone.utc):
            db.execute("DELETE FROM alert_events WHERE event_key=?",(alert_row[0],))
            alert_row=None
    tasks=[{"id":r[0],"description":r[1],"priority":r[2],"due_start_at":_time(bot_module,r[3]),"due_at":_time(bot_module,r[4]),
            "location":r[5],"in_progress":bool(r[6]),"blocked":bool(r[7]),"blocked_reason":r[8],"started_at":r[9],"completed":bool(r[10])} for r in tasks_rows]
    issues=[{"id":r[0],"category":bot_module.ISSUE_TYPES.get(r[1],"Другое"),"description":r[2],"location":r[3],
             "status":bot_module.issue_status_label(r[4]),"status_code":r[4],"assignee_user_id":r[5],"assigned_to_me":r[5]==user_id,
             "reporter":r[6],"created_at":r[7],"assignee_name":r[8]} for r in issue_rows]
    alert={"status":alert_row[1],"location":alert_row[2],"types":alert_row[3],"sources":alert_row[4].splitlines(),"updated_at":_time(bot_module,alert_row[5])} if alert_row else None
    staff=[{"user_id":r[0],"name":r[1],"arrival":_time(bot_module,r[2]),"departure":_time(bot_module,r[3]),"shift":r[4],"needs_review":bool(r[5])} for r in staff_rows]
    return {"registered":True,"user_id":user_id,"name":profile[0],"username":profile[1],"is_admin":is_admin,
            "attendance":{"today":attendance_today,"week":{"shifts":len(closed),"worked_minutes":sum(r[1] or 0 for r in closed),
            "overtime_minutes":sum((r[2] or 0) for r in closed if not r[3]),"days":week_days}},
            "tasks":tasks,"issues":issues,"alert":alert,"admin":{"staff":staff,"pending_reviews":pending_reviews,
            "reviews":[{"work_date":r[0],"user_id":r[1],"name":r[2],"arrival":_time(bot_module,r[3]),"departure":_time(bot_module,r[4]),
            "worked_minutes":r[5] or 0,"overtime_minutes":r[6] or 0} for r in review_rows]} if is_admin else None}


def create_app(bot_module, telegram_bot, bot_token: str, admin_ids: set[int], allowed_origins: set[str] | None = None) -> web.Application:
    origins=allowed_origins or set()
    app=web.Application(client_max_size=(MAX_IMAGE_BYTES*4//3)+128_000)
    app["bot_module"]=bot_module
    app["telegram_bot"]=telegram_bot
    app["admin_ids"]=set(admin_ids)

    @web.middleware
    async def security(request, handler):
        origin=request.headers.get("Origin","")
        if request.path.startswith("/api/"):
            if request.method=="OPTIONS":
                if origin not in origins:return web.Response(status=403)
                response=web.Response(status=204)
            else:
                if origin and origin not in origins:
                    return web.json_response({"ok":False,"error":"Origin not allowed"},status=403)
                try: request["tg_user"]=validate_init_data(request.headers.get("X-Telegram-Init-Data",""),bot_token)
                except web.HTTPUnauthorized as exc: return web.json_response({"ok":False,"error":exc.text},status=401)
                response=await handler(request)
        else:
            response=await handler(request)
        if origin and origin in origins:
            response.headers["Access-Control-Allow-Origin"]=origin
            response.headers["Vary"]="Origin"
            response.headers["Access-Control-Allow-Headers"]="Content-Type, X-Telegram-Init-Data"
            response.headers["Access-Control-Allow-Methods"]="GET, POST, OPTIONS"
        return response
    app.middlewares.append(security)

    def json_error(message,status=400): return web.json_response({"ok":False,"error":message},status=status)
    def current_dashboard(request): return dashboard_data(bot_module,request["tg_user"],admin_ids)

    async def health(_request): return web.json_response({"ok":True,"service":"garant-logistic","time":datetime.now(timezone.utc).isoformat()})
    async def dashboard(request): return web.json_response(current_dashboard(request))

    async def attendance(request):
        user=request["tg_user"]; user_id=user["id"]
        name=bot_module.employee_name(user_id)
        if not name:return json_error("Сначала зарегистрируйте ФИО через /start в чате с ботом.",403)
        try: payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать действие.")
        action=payload.get("action"); now=datetime.now(bot_module.LOCAL_TZ); today=now.date().isoformat(); stamp=now.isoformat(timespec="minutes")
        lat,lon=payload.get("latitude"),payload.get("longitude")
        if action in ("arrival","departure") and (not isinstance(lat,(int,float)) or not isinstance(lon,(int,float)) or not (-90<=lat<=90 and -180<=lon<=180)):
            return json_error("Для прихода и ухода разрешите геолокацию и отметьтесь на месте.")
        actor=f"@{user['username']}" if user.get("username") else f"Telegram ID {user_id}"
        notify_admin=False; notice_date=today
        with bot_module.db_connection() as db:
            if action=="arrival":
                shift=payload.get("shift")
                if shift not in ("07","10"):return json_error("Выберите одну из двух смен.")
                existing=db.execute("SELECT arrival_at FROM attendance WHERE work_date=? AND user_id=?",(today,user_id)).fetchone()
                if existing and existing[0]:return json_error("Приход уже отмечен сегодня.",409)
                db.execute("INSERT INTO attendance(work_date,user_id,employee_name,shift_code,arrival_at,arrival_actor,arrival_lat,arrival_lon) "
                    "VALUES(?,?,?,?,?,?,?,?) ON CONFLICT(work_date,user_id) DO UPDATE SET employee_name=excluded.employee_name,shift_code=excluded.shift_code,"
                    "arrival_at=excluded.arrival_at,arrival_actor=excluded.arrival_actor,arrival_lat=excluded.arrival_lat,arrival_lon=excluded.arrival_lon",
                    (today,user_id,name,shift,stamp,actor,lat,lon))
            elif action=="break_start":
                row=db.execute("SELECT arrival_at,departure_at,break_started_at FROM attendance WHERE work_date=? AND user_id=?",(today,user_id)).fetchone()
                if not row or not row[0] or row[1]:return json_error("Сначала начните открытую смену.",409)
                if row[2]:return json_error("Перерыв уже начат.",409)
                db.execute("UPDATE attendance SET break_started_at=? WHERE work_date=? AND user_id=?",(stamp,today,user_id))
            elif action=="break_end":
                row=db.execute("SELECT break_started_at FROM attendance WHERE work_date=? AND user_id=?",(today,user_id)).fetchone()
                if not row or not row[0]:return json_error("Сейчас нет начатого перерыва.",409)
                started=datetime.fromisoformat(row[0]).astimezone(timezone.utc)
                minutes=max(0,int((now.astimezone(timezone.utc)-started).total_seconds()//60))
                db.execute("UPDATE attendance SET break_started_at=NULL,break_minutes=break_minutes+? WHERE work_date=? AND user_id=?",(minutes,today,user_id))
            elif action=="departure":
                yesterday=(now.date()-timedelta(days=1)).isoformat()
                row=db.execute("SELECT work_date,arrival_at,break_started_at,break_minutes FROM attendance WHERE user_id=? AND work_date>=? "
                    "AND arrival_at IS NOT NULL AND departure_at IS NULL ORDER BY work_date DESC LIMIT 1",(user_id,yesterday)).fetchone()
                if not row:return json_error("Открытая смена не найдена.",409)
                notice_date,arrival_at,break_started,break_minutes=row
                if break_started:
                    pause=datetime.fromisoformat(break_started).astimezone(timezone.utc)
                    break_minutes=(break_minutes or 0)+max(0,int((now.astimezone(timezone.utc)-pause).total_seconds()//60))
                elapsed=max(0,int((now.astimezone(timezone.utc)-datetime.fromisoformat(arrival_at).astimezone(timezone.utc)).total_seconds()//60))
                worked=max(0,elapsed-(break_minutes or 0)); overtime=max(0,worked-480); needs_review=(break_minutes or 0)==0
                db.execute("UPDATE attendance SET departure_at=?,departure_actor=?,departure_lat=?,departure_lon=?,employee_name=?,break_started_at=NULL,break_minutes=?,"
                    "worked_minutes=?,workday_units=?,overtime_minutes=?,review_required=? WHERE work_date=? AND user_id=? AND departure_at IS NULL",
                    (stamp,actor,lat,lon,name,break_minutes or 0,worked,round(worked/480,4),overtime,int(needs_review),notice_date,user_id))
                notify_admin=needs_review
            else:return json_error("Неизвестное действие.")
        if notify_admin:
            keyboard=InlineKeyboardMarkup([[InlineKeyboardButton("Одобрить табель",callback_data=f"attendance_record_review:{notice_date}:{user_id}")]])
            for admin_id in admin_ids:
                try:await telegram_bot.send_message(chat_id=admin_id,text=f"Проверка табеля: {name}, {notice_date}. Перерыв не отмечен; запись ожидает проверки.",reply_markup=keyboard)
                except Exception:log.warning("Could not notify an admin about attendance review")
        return web.json_response({"ok":True,"dashboard":current_dashboard(request)})

    async def task_action(request):
        user=request["tg_user"]; user_id=user["id"]; task_id=int(request.match_info["task_id"])
        try:payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать действие.")
        action=payload.get("action"); now=datetime.now(timezone.utc)
        with bot_module.db_connection() as db:
            task=db.execute("SELECT description,assignee_user_id,priority,due_start_at,due_at,location FROM tasks WHERE id=?",(task_id,)).fetchone()
            row=db.execute("SELECT completed,in_progress,started_at,blocked,blocked_reason,has_photo,message_chat_id,message_thread_id,message_id "
                "FROM task_recipients WHERE task_id=? AND chat_id=? AND is_current=1",(task_id,user_id)).fetchone()
            if not task or not row or task[1]!=user_id:return json_error("Это задание вам не назначено.",403)
            if row[0]:return json_error("Задание уже завершено.",409)
            if action=="progress":
                if row[1]:return json_error("Задание уже в процессе.",409)
                db.execute("UPDATE task_recipients SET in_progress=1,started_by=?,started_at=? WHERE task_id=? AND chat_id=? AND is_current=1 AND completed=0 AND in_progress=0",
                    (bot_module.employee_name(user_id) or "Сотрудник",now.isoformat(timespec="seconds"),task_id,user_id))
            elif action=="done":
                if not row[1]:return json_error("Сначала нажмите «Начать работу».",409)
                duration=max(0,int((now-datetime.fromisoformat(row[2]).astimezone(timezone.utc)).total_seconds())) if row[2] else None
                changed=db.execute("UPDATE task_recipients SET completed=1,completed_by=?,completed_at=?,duration_seconds=? WHERE task_id=? AND chat_id=? AND is_current=1 AND completed=0",
                    (bot_module.employee_name(user_id) or "Сотрудник",now.isoformat(timespec="seconds"),duration,task_id,user_id)).rowcount
                if not changed:return json_error("Статус уже изменён.",409)
            elif action=="block":
                reason=str(payload.get("reason","")).strip()[:500]
                if len(reason)<3:return json_error("Укажите причину блокировки.")
                db.execute("UPDATE task_recipients SET blocked=1,blocked_reason=? WHERE task_id=? AND chat_id=? AND is_current=1",(reason,task_id,user_id))
            elif action=="resume":db.execute("UPDATE task_recipients SET blocked=0,blocked_reason=NULL WHERE task_id=? AND chat_id=? AND is_current=1",(task_id,user_id))
            else:return json_error("Неизвестное действие.")
        await _refresh_task_card(bot_module,telegram_bot,task_id,user_id,task,row)
        return web.json_response({"ok":True,"dashboard":current_dashboard(request)})

    async def create_task(request):
        user=request["tg_user"]; user_id=user["id"]
        if user_id not in admin_ids:return json_error("Создавать задания может только руководитель.",403)
        try:payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать задание.")
        description=str(payload.get("description","")).strip()[:2000]; assignee=payload.get("assignee")
        if len(description)<3 or not isinstance(assignee,int):return json_error("Нужны описание задания и исполнитель.")
        priority=payload.get("priority","normal")
        if priority not in {"urgent","high","normal","low"}:return json_error("Неизвестный приоритет.")
        start_at=due_at=None; date_text=str(payload.get("date","")).strip(); interval=str(payload.get("interval","")).strip()
        if bool(date_text)!=bool(interval):return json_error("Для срока выберите одновременно день и интервал.")
        if date_text:
            try:
                day=datetime.strptime(date_text,"%Y-%m-%d").date(); start_text,end_text=re.split(r"[-–]",interval)
                start=datetime.strptime(f"{day} {start_text}","%Y-%m-%d %H:%M").replace(tzinfo=bot_module.LOCAL_TZ)
                end=datetime.strptime(f"{day} {end_text}","%Y-%m-%d %H:%M").replace(tzinfo=bot_module.LOCAL_TZ)
                if end<=start or day<datetime.now(bot_module.LOCAL_TZ).date() or day>datetime.now(bot_module.LOCAL_TZ).date()+timedelta(days=14):raise ValueError
                start_at=start.isoformat(timespec="minutes");due_at=end.isoformat(timespec="minutes")
            except ValueError:return json_error("Проверьте день и интервал задания.")
        location=str(payload.get("location","")).strip()[:300]
        with bot_module.db_connection() as db:
            person=db.execute("SELECT e.full_name FROM employees e JOIN subscribers s ON s.chat_id=e.user_id WHERE e.user_id=?",(assignee,)).fetchone()
            if not person:return json_error("Этот сотрудник ещё не активировал бота.",409)
            cur=db.execute("INSERT INTO tasks(description,created_by,assignee_user_id,requires_progress,priority,due_start_at,due_at,location) VALUES(?,?,?,1,?,?,?,?)",
                (description,user_id,assignee,priority,start_at,due_at,location))
            task_id=cur.lastrowid
        priority_title={"urgent":"Срочно","high":"Высокий","normal":"Обычный","low":"Низкий"}[priority]
        suffix=f"\nПриоритет: {priority_title}"
        if due_at:suffix+=f"\nВыполнить: {start:%d.%m} · {start:%H:%M}–{end:%H:%M}"
        if location:suffix+=f"\nЗона/заказ: {location}"
        card=f"📋 ЗАДАНИЕ #{task_id}!\n\n{description}\n\nИсполнитель: {person[0]}{suffix}\nСтатус: ⏳ Ожидает выполнения"
        keyboard=InlineKeyboardMarkup([[InlineKeyboardButton("🟡 В процессе",callback_data=f"task_progress:{task_id}")],
            [InlineKeyboardButton("⛔ Заблокировано",callback_data=f"task_block:{task_id}"),InlineKeyboardButton("📷 Фото результата",callback_data=f"task_proof:{task_id}")]])
        try:
            destination=bot_module.forum_destination("tasks")
            if destination:
                sent=await telegram_bot.send_message(chat_id=destination[0],message_thread_id=destination[1],text=card,reply_markup=keyboard)
                msg_chat,msg_thread=destination
            else:
                sent=await telegram_bot.send_message(chat_id=assignee,text=card,reply_markup=keyboard)
                msg_chat,msg_thread=assignee,None
            with bot_module.db_connection() as db:
                db.execute("INSERT INTO task_recipients(task_id,chat_id,message_chat_id,message_thread_id,message_id,has_photo) VALUES(?,?,?,?,?,0)",
                    (task_id,assignee,msg_chat,msg_thread,sent.message_id))
            await telegram_bot.send_message(chat_id=assignee,text=f"📋 Вам назначено задание #{task_id}.")
        except Exception as exc:
            log.exception("Mini App task delivery failed")
            with bot_module.db_connection() as db:db.execute("DELETE FROM tasks WHERE id=?",(task_id,))
            return json_error("Не удалось отправить задание. Проверьте, что исполнитель запустил бота.",502)
        return web.json_response({"ok":True,"id":task_id,"dashboard":current_dashboard(request)})

    async def issue_action(request):
        user=request["tg_user"];user_id=user["id"];issue_id=int(request.match_info["issue_id"])
        try:payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать действие.")
        action=payload.get("action");assignee=payload.get("assignee")
        with bot_module.db_connection() as db:
            issue=db.execute("SELECT reporter_user_id,assignee_user_id,status FROM warehouse_issues WHERE id=?",(issue_id,)).fetchone()
            if not issue:return json_error("Заявка не найдена.",404)
            if action=="assign":
                if user_id not in admin_ids:return json_error("Назначать ответственного может только руководитель.",403)
                if not isinstance(assignee,int):return json_error("Выберите исполнителя.")
                active=db.execute("SELECT 1 FROM employees e JOIN subscribers s ON s.chat_id=e.user_id WHERE e.user_id=?",(assignee,)).fetchone()
                if not active:return json_error("Исполнитель не зарегистрирован.",409)
                if issue[2]=="closed":return json_error("Заявка уже закрыта.",409)
                db.execute("UPDATE warehouse_issues SET assignee_user_id=?,status='assigned' WHERE id=? AND status!='closed'",(assignee,issue_id))
            elif action in {"working","closed"}:
                if user_id!=issue[1] and user_id not in admin_ids:return json_error("Изменять статус может ответственный или руководитель.",403)
                if action not in ISSUE_TRANSITIONS.get(issue[2],set()):return json_error("Этап заявки уже изменён.",409)
                if action=="working":db.execute("UPDATE warehouse_issues SET status='working',started_at=COALESCE(started_at,CURRENT_TIMESTAMP) WHERE id=? AND status='assigned'",(issue_id,))
                else:db.execute("UPDATE warehouse_issues SET status='closed',closed_at=CURRENT_TIMESTAMP WHERE id=? AND status IN ('assigned','working')",(issue_id,))
            else:return json_error("Неизвестное действие.")
        await bot_module.refresh_issue_card(telegram_bot,issue_id)
        if action=="assign":
            try:await telegram_bot.send_message(chat_id=assignee,text=f"🛠 Вам назначена заявка #{issue_id}. Откройте раздел «Заявки о проблемах».")
            except Exception:pass
        elif action=="closed":
            try:await telegram_bot.send_message(chat_id=issue[0],text=f"✅ Ваша заявка #{issue_id} закрыта.")
            except Exception:pass
        return web.json_response({"ok":True,"dashboard":current_dashboard(request)})

    async def create_issue(request):
        user=request["tg_user"];user_id=user["id"];name=bot_module.employee_name(user_id)
        if not name:return json_error("Сначала зарегистрируйте ФИО через /start.",403)
        try:payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать заявку.")
        category=payload.get("category");description=str(payload.get("description","")).strip()[:2500];location=str(payload.get("location","")).strip()[:300]
        if category not in bot_module.ISSUE_TYPES or len(description)<4:return json_error("Выберите тип и подробно опишите проблему.")
        image=None
        if payload.get("image"):
            try:image=base64.b64decode(str(payload["image"]).split(",",1)[-1],validate=True)
            except (ValueError,TypeError):return json_error("Фото имеет неверный формат.")
            if len(image)>MAX_IMAGE_BYTES:return json_error("Фото должно быть не больше 8 МБ.")
        destination=bot_module.forum_destination("issues")
        if not destination:return json_error("Тема заявок не настроена. Сообщите руководителю.",503)
        with bot_module.db_connection() as db:
            cur=db.execute("INSERT INTO warehouse_issues(reporter_user_id,reporter_name,category,description,location) VALUES(?,?,?,?,?)",(user_id,name,category,description,location))
            issue_id=cur.lastrowid
        chat_id,thread_id=destination;photo_file_id=None
        try:
            if image:
                sent_photo=await telegram_bot.send_photo(chat_id=chat_id,message_thread_id=thread_id,photo=InputFile(image,filename="issue.jpg"),caption=f"📷 Фото заявки #{issue_id}")
                if sent_photo.photo:photo_file_id=sent_photo.photo[-1].file_id
            body=bot_module.issue_card_text(issue_id,category,description,location,name,"new",None)
            posted=await telegram_bot.send_message(chat_id=chat_id,message_thread_id=thread_id,text=body,reply_markup=bot_module.issue_status_keyboard(issue_id,"new",None),disable_web_page_preview=True)
            with bot_module.db_connection() as db:db.execute("UPDATE warehouse_issues SET photo_file_id=?,message_chat_id=?,message_id=? WHERE id=?",(photo_file_id,posted.chat_id,posted.message_id,issue_id))
        except Exception:
            log.exception("Mini App issue publication failed")
            with bot_module.db_connection() as db:db.execute("DELETE FROM warehouse_issues WHERE id=?",(issue_id,))
            return json_error("Не удалось отправить заявку в рабочую тему. Повторите попытку.",502)
        return web.json_response({"ok":True,"id":issue_id,"dashboard":current_dashboard(request)})

    async def broadcast(request):
        user=request["tg_user"]
        if user["id"] not in admin_ids:return json_error("Рабочее объявление может отправить только руководитель.",403)
        try:payload=await request.json()
        except (ValueError,json.JSONDecodeError):return json_error("Не удалось прочитать объявление.")
        content=str(payload.get("text","")).strip()[:3500]
        if len(content)<3:return json_error("Напишите текст объявления.")
        destination=bot_module.forum_destination("work")
        if not destination:return json_error("Тема рабочих объявлений не настроена.",503)
        await telegram_bot.send_message(chat_id=destination[0],message_thread_id=destination[1],text=f"👥 СОТРУДНИКИ!\n\n{content}",disable_web_page_preview=True)
        return web.json_response({"ok":True})

    async def approve_review(request):
        user=request["tg_user"]
        if user["id"] not in admin_ids:return json_error("Подтверждать табель может только руководитель.",403)
        try:payload=await request.json();employee_id=int(payload.get("user_id"))
        except (ValueError,TypeError,json.JSONDecodeError):return json_error("Некорректная запись.")
        work_date=request.match_info["work_date"]
        try:datetime.strptime(work_date,"%Y-%m-%d")
        except ValueError:return json_error("Некорректная дата.")
        with bot_module.db_connection() as db:
            row=db.execute("SELECT worked_minutes,overtime_minutes,review_required FROM attendance WHERE work_date=? AND user_id=?",(work_date,employee_id)).fetchone()
            if not row or not row[2]:return json_error("Запись уже проверена.",409)
            db.execute("UPDATE attendance SET review_required=0,approved_by=?,approved_at=CURRENT_TIMESTAMP WHERE work_date=? AND user_id=?",(user["id"],work_date,employee_id))
            db.execute("INSERT INTO attendance_audit(work_date,user_id,changed_by,change_type,before_data,after_data,reason) VALUES(?,?,?,?,?,?,?)",
                (work_date,employee_id,user["id"],"approved_unrecorded_break",str(row),str((row[0],row[1],0)),"Руководитель подтвердил запись в Mini App"))
        try:await telegram_bot.send_message(chat_id=employee_id,text=f"Запись табеля за {work_date} проверена руководителем.")
        except Exception:pass
        return web.json_response({"ok":True,"dashboard":current_dashboard(request)})

    async def export_attendance(request):
        user=request["tg_user"]
        if user["id"] not in admin_ids:return json_error("Excel доступен только руководителю.",403)
        from io import BytesIO
        from openpyxl import Workbook
        from openpyxl.styles import Font,PatternFill
        try:
            start=request.query.get("from",datetime.now(bot_module.LOCAL_TZ).date().replace(day=1).isoformat())
            end=request.query.get("to",datetime.now(bot_module.LOCAL_TZ).date().isoformat())
            date.fromisoformat(start);date.fromisoformat(end)
            if start>end:raise ValueError
        except ValueError:return json_error("Укажите даты в формате ГГГГ-ММ-ДД.")
        with bot_module.db_connection() as db:
            rows=db.execute("SELECT work_date,employee_name,shift_code,arrival_at,departure_at,break_minutes,worked_minutes,overtime_minutes,review_required,arrival_lat,arrival_lon,departure_lat,departure_lon "
                "FROM attendance WHERE work_date BETWEEN ? AND ? ORDER BY work_date,employee_name COLLATE NOCASE",(start,end)).fetchall()
        workbook=Workbook();sheet=workbook.active;sheet.title="Рабочее время"
        headers=["Дата","Сотрудник","Смена","Приход","Уход","Перерыв, мин","Часы","Переработка, ч","Проверка","Геолокация прихода","Геолокация ухода"]
        sheet.append(headers)
        for cell in sheet[1]:cell.font=Font(bold=True,color="FFFFFF");cell.fill=PatternFill("solid",fgColor="24486D")
        for r in rows:
            worked=(r[6] or 0) if r[4] else 0;overtime=0 if r[8] else (r[7] or 0)
            arrival=f"https://maps.google.com/?q={r[9]},{r[10]}" if r[9] is not None and r[10] is not None else ""
            departure=f"https://maps.google.com/?q={r[11]},{r[12]}" if r[11] is not None and r[12] is not None else ""
            sheet.append([r[0],bot_module.excel_safe_text(r[1]),{"07":"07:00–16:00","10":"10:00–19:00"}.get(r[2],""),_time(bot_module,r[3]),_time(bot_module,r[4]),r[5] or 0,worked/60,overtime/60,"Нужна проверка" if r[8] else "Да" if r[4] else "Смена открыта",arrival,departure])
        for idx,width in enumerate([14,28,18,14,14,16,12,18,20,42,42],1):sheet.column_dimensions[chr(64+idx)].width=width
        sheet.freeze_panes="A2";sheet.auto_filter.ref=sheet.dimensions
        output=BytesIO();workbook.save(output)
        return web.Response(body=output.getvalue(),content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition":f'attachment; filename="attendance_{start}_{end}.xlsx"'})

    async def static_index(_request):return web.FileResponse(Path(__file__).resolve().parent/"webapp"/"index.html")
    async def static_file(request):
        name=request.match_info["name"]
        if name not in {"app.js","app.css","config.js","icon.svg"}:raise web.HTTPNotFound()
        return web.FileResponse(Path(__file__).resolve().parent/"webapp"/name)

    app.router.add_get("/health",health)
    app.router.add_get("/api/dashboard",dashboard)
    app.router.add_post("/api/attendance",attendance)
    app.router.add_post("/api/tasks",create_task)
    app.router.add_post("/api/tasks/{task_id:\\d+}",task_action)
    app.router.add_post("/api/issues",create_issue)
    app.router.add_post("/api/issues/{issue_id:\\d+}",issue_action)
    app.router.add_post("/api/broadcast",broadcast)
    app.router.add_post("/api/reviews/{work_date}",approve_review)
    app.router.add_get("/api/export",export_attendance)
    app.router.add_route("OPTIONS","/api/{tail:.*}",lambda _request:web.Response(status=204))
    app.router.add_get("/",static_index)
    app.router.add_get("/{name:.*}",static_file)
    return app


async def _refresh_task_card(bot_module,telegram_bot,task_id,user_id,task,row):
    with bot_module.db_connection() as db:
        current=db.execute("SELECT completed,in_progress,started_at,blocked,blocked_reason,has_photo,message_chat_id,message_id FROM task_recipients "
            "WHERE task_id=? AND chat_id=? AND is_current=1",(task_id,user_id)).fetchone()
    if not current:return
    name=bot_module.employee_name(user_id) or "Исполнитель"
    status="✅ Выполнено" if current[0] else f"⛔ Заблокировано: {current[4]}" if current[3] else "🟡 В процессе" if current[1] else "⏳ Ожидает выполнения"
    text=f"📋 ЗАДАНИЕ #{task_id}!\n\n{task[0]}\n\nИсполнитель: {name}\nСтатус: {status}"
    if current[0] and current[2]:
        duration=max(0,int((datetime.now(timezone.utc)-datetime.fromisoformat(current[2]).astimezone(timezone.utc)).total_seconds()))
        text+=f"\nВремя выполнения: {bot_module.format_task_duration(duration)}"
    if task[4]:
        end=datetime.fromisoformat(task[4]).astimezone(bot_module.LOCAL_TZ);start=datetime.fromisoformat(task[3]).astimezone(bot_module.LOCAL_TZ) if task[3] else end
        text+=f"\nВыполнить: {start:%d.%m} · {start:%H:%M}–{end:%H:%M}"
    if task[5]:text+=f"\nЗона/заказ: {task[5]}"
    markup=None if current[0] else InlineKeyboardMarkup(
        [[InlineKeyboardButton("✅ Выполнено",callback_data=f"task_done:{task_id}")] if current[1] else [InlineKeyboardButton("🟡 В процессе",callback_data=f"task_progress:{task_id}")],
         [InlineKeyboardButton("⛔ Заблокировано",callback_data=f"task_block:{task_id}"),InlineKeyboardButton("📷 Фото результата",callback_data=f"task_proof:{task_id}")]])
    try:
        if current[6] and current[7]:
            if current[5]:await telegram_bot.edit_message_caption(chat_id=current[6],message_id=current[7],caption=text,reply_markup=markup)
            else:await telegram_bot.edit_message_text(chat_id=current[6],message_id=current[7],text=text,reply_markup=markup)
        await bot_module.refresh_task_progress(type("MiniContext",(),{"bot":telegram_bot})(),task_id)
    except Exception as exc:log.info("Could not refresh task card %s (%s)",task_id,type(exc).__name__)
