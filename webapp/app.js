(() => {
  const tg = window.Telegram?.WebApp;
  const apiBase = String(window.APP_CONFIG?.apiBase || "").replace(/\/$/, "");
  const app = document.getElementById("app");
  const modal = document.getElementById("modal");
  const toastNode = document.getElementById("toast");
  const state = { data: null, page: "home", demo: false, busy: false };
  const CHART_MAX_HOURS = 18;

  const demoDays={};
  const demoHours=[8,0,8,0,7.5,8,0];
  for(let i=0;i<7;i++){const date=new Date();date.setDate(date.getDate()-(6-i));const key=date.toLocaleDateString("en-CA",{timeZone:"Europe/Kyiv"});if(demoHours[i])demoDays[key]={hours:demoHours[i],overtime:0};}
  const demo = {
    registered: true, user_id: 1, name: "Сотрудник", username: "", is_admin: false,
    attendance: { today: {state:"not_started",shift:null,arrival:null,departure:null,break_started:null,break_minutes:0,worked_minutes:0,overtime_minutes:0,review_required:false},
      week: {shifts:4,worked_minutes:1890,overtime_minutes:150,days:demoDays} },
    tasks: [
      {id:184,description:"Перевірити палети в рядах 11–12",priority:"high",due_start_at:null,due_at:null,location:"Сектор B",in_progress:true,blocked:false,completed:false},
      {id:183,description:"Підготувати зону відвантаження до зміни",priority:"normal",due_start_at:null,due_at:null,location:"Док 3",in_progress:false,blocked:false,completed:false}
    ],
    issues: [{id:29,category:"Поломка техніки",description:"Не фіксується гальмо на візку",location:"Ряд 8",status:"В работе",assigned_to_me:true}],
    alert:null,
    admin:{pending_reviews:2,staff:[{user_id:2,name:"Дарина Іващенко",arrival:new Date().toISOString(),shift:"07"},{user_id:3,name:"Віктор Рощенко",arrival:null,shift:null},{user_id:4,name:"Лейла Джафарова",arrival:new Date().toISOString(),shift:"10"}]}
  };
  const text = (value) => String(value ?? "");
  const escape = (value) => text(value).replace(/[&<>"']/g, (ch) => ({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[ch]));
  const todayLabel = new Intl.DateTimeFormat("ru-RU", {weekday:"long",day:"numeric",month:"long"}).format(new Date());
  const time = (stamp) => stamp ? new Intl.DateTimeFormat("ru-RU", {hour:"2-digit",minute:"2-digit",timeZone:"Europe/Kyiv"}).format(new Date(stamp)) : "—";
  const longDate = (stamp) => stamp ? new Intl.DateTimeFormat("ru-RU", {day:"numeric",month:"short",timeZone:"Europe/Kyiv"}).format(new Date(stamp)) : "";
  const hours = (minutes) => `${(Number(minutes || 0)/60).toLocaleString("ru-RU",{maximumFractionDigits:1})}`;
  const initials = (name) => text(name).trim().split(/\s+/).slice(0,2).map((part) => part[0]?.toUpperCase() || "").join("") || "GL";

  async function api(path, options = {}) {
    if (state.demo) return null;
    const response = await fetch(`${apiBase}${path}`, {
      ...options,
      headers: {"Content-Type":"application/json","X-Telegram-Init-Data":tg?.initData || "", ...(options.headers || {})}
    });
    let result;
    try { result = await response.json(); } catch { throw new Error("Сервер вернул неожиданный ответ."); }
    if (!response.ok) throw new Error(result.error || "Не удалось выполнить запрос.");
    return result;
  }
  async function refresh() {
    if (!apiBase || !tg?.initData) {
      if (tg?.initData) {
        app.innerHTML = `<div class="empty"><strong>Сервер приложения ещё не подключён</strong>Проверьте настройки API на странице проекта Vercel.</div>`;
        return;
      }
      state.demo = true; state.data = demo; draw(); return;
    }
    try {
      state.data = await api("/api/dashboard"); state.demo = false;
      if (!state.data.registered) {
        app.innerHTML = `<div class="empty"><strong>Сначала активируйте бота</strong>Откройте личный чат с ботом, отправьте /start и укажите ФИО. После этого рабочий кабинет будет доступен здесь.</div>`;
        return;
      }
      draw();
    }
    catch (error) {
      if (state.data) {
        draw();
        showToast("Связь прервалась. Данные на экране сохранены.");
      } else {
        app.innerHTML = `<div class="empty connection-error"><div class="connection-icon">↻</div><strong>Не удалось подключиться</strong><span>Сервер временно недоступен. Проверьте интернет и попробуйте ещё раз.</span><button class="btn secondary" id="retry-connection">Повторить подключение</button></div>`;
        document.getElementById("retry-connection").onclick = refresh;
      }
    }
  }
  function showToast(message) {
    toastNode.textContent = message; toastNode.classList.add("visible");
    clearTimeout(showToast.timer); showToast.timer = setTimeout(() => toastNode.classList.remove("visible"), 2700);
    try { tg?.HapticFeedback?.notificationOccurred("success"); } catch {}
  }
  function setPage(page) {
    state.page = page;
    document.querySelectorAll(".nav-item").forEach((node) => node.classList.toggle("active",node.dataset.page===page));
    draw();
  }
  function showModal(title, body, onReady) {
    modal.innerHTML = `<div class="modal-top"><h2>${escape(title)}</h2><button class="close" data-close>×</button></div>${body}`;
    modal.showModal(); modal.querySelector("[data-close]").onclick = () => modal.close();
    if (onReady) onReady(modal);
  }
  function alertCard() {
    if(state.demo)return `<div class="alert safe"><div class="alert-icon">i</div><div class="alert-body"><strong>Оперативная информация</strong><p>Оповещения о тревоге и отбое доступны при открытии кабинета через Telegram.</p></div></div>`;
    const alert=state.data.alert;
    if (!alert) return `<div class="alert safe"><div class="alert-icon">✓</div><div class="alert-body"><strong>Оповещения источников</strong><p>Новых подтверждённых сообщений об угрозе нет.</p><small>Мониторинг работает · последние данные обновляются автоматически</small></div></div>`;
    const cleared=alert.status==="clear";
    return `<div class="alert ${cleared?"safe":""}"><div class="alert-icon">${cleared?"✓":"!"}</div><div class="alert-body"><strong>${cleared?"ОТБОЙ":alert.status==="alarm"?"ВОЗДУШНАЯ ТРЕВОГА":"СООБЩЕНИЕ ОБ УГРОЗЕ"}</strong><p>${escape(alert.location||"Киев и область")} · ${escape((alert.types||"").replaceAll(","," · ")||"следите за официальными сообщениями")}</p><small>${cleared?"Проверяйте обстановку по официальным каналам":"Действуйте по инструкции и пройдите в укрытие"}</small>${alert.sources?.length?`<div class="file-note">Источники: ${escape(alert.sources.slice(0,3).join(" · "))}</div>`:""}</div></div>`;
  }
  function dayChart() {
    const days=state.data.attendance.week.days||{};
    const now=new Date();
    const today=state.data.attendance.today;
    const activeToday=["working","on_break"].includes(today.state)&&today.arrival&&!today.departure;
    const currentMinutes=liveWorkedMinutes(today,now);
    const todayKey=now.toLocaleDateString("en-CA",{timeZone:"Europe/Kyiv"});
    const dates=Array.from({length:7},(_,i)=>{const d=new Date(now);d.setDate(d.getDate()-(6-i));return d;});
    const total=Number(state.data.attendance.week.worked_minutes||0)+(activeToday?currentMinutes:0);
    return `<div class="card week"><div class="week-line"><div><span class="eyebrow">За последние 7 дней</span><strong><span data-week-worked>${hours(total)}</span> <em>часов</em></strong></div><span class="live-label"><i class="dot"></i> обновляется</span></div><div class="chart" role="img" aria-label="Отработанные часы по дням">${dates.map(date=>{const key=date.toLocaleDateString("en-CA",{timeZone:"Europe/Kyiv"});const day=days[key]||{};const value=key===todayKey&&activeToday?currentMinutes/60:Number(day.hours||0);const height=Math.min(100,Math.max(value>0?2:0,(value/CHART_MAX_HOURS)*100));const dayLabel=new Intl.DateTimeFormat("ru-RU",{weekday:"short",timeZone:"Europe/Kyiv"}).format(date).replace(".","");return `<div class="bar-wrap ${key===todayKey?"today":""}" title="${dayLabel}: ${hours(value*60)} ч"><div class="bar-value" data-bar-value="${key}">${value?`${hours(value*60)} ч`:""}</div><div class="bar-track"><div class="bar-fill ${key===todayKey&&activeToday?"bar-live":""}" data-bar-fill="${key}" style="--height:${height}%"></div></div><small>${dayLabel}</small></div>`}).join("")}</div><div class="chart-caption"><span>0 ч</span><span>Шкала: до 18 ч в день</span></div></div>`;
  }
  function liveWorkedMinutes(today,now=new Date()) {
    if (!today?.arrival || today.departure || !["working","on_break"].includes(today.state)) return Number(today?.worked_minutes||0);
    const arrival=new Date(today.arrival).getTime();
    if (!Number.isFinite(arrival)) return Number(today.worked_minutes||0);
    let pause=Number(today.break_minutes||0)*60_000;
    if (today.break_started) {
      const pauseStart=new Date(today.break_started).getTime();
      if (Number.isFinite(pauseStart)) pause+=Math.max(0,now.getTime()-pauseStart);
    }
    return Math.max(0,Math.floor((now.getTime()-arrival-pause)/60_000));
  }
  function workedClock(minutes) {
    const total=Math.max(0,Math.floor(Number(minutes||0)));
    return `${String(Math.floor(total/60)).padStart(2,"0")}:${String(total%60).padStart(2,"0")}`;
  }
  function updateLiveUi() {
    if (!state.data || state.demo) return;
    const today=state.data.attendance.today;
    const minutes=liveWorkedMinutes(today);
    const percent=Math.min(100,Math.round(minutes/480*100));
    const clock=document.getElementById("today-worked-clock");
    if(clock)clock.textContent=workedClock(minutes);
    const ring=document.getElementById("today-progress-ring");
    if(ring)ring.style.setProperty("--progress",`${percent*3.6}deg`);
    const ringLabel=document.getElementById("today-progress-label");
    if(ringLabel)ringLabel.textContent=`${percent}%`;
    const todayKey=new Date().toLocaleDateString("en-CA",{timeZone:"Europe/Kyiv"});
    const activeToday=["working","on_break"].includes(today.state)&&today.arrival&&!today.departure;
    const weekly=Number(state.data.attendance.week.worked_minutes||0)+(activeToday?minutes:0);
    document.querySelectorAll("[data-week-worked]").forEach(node=>node.textContent=hours(weekly));
    if(activeToday){
      const fill=document.querySelector(`[data-bar-fill="${todayKey}"]`);
      const value=document.querySelector(`[data-bar-value="${todayKey}"]`);
      if(fill){fill.style.setProperty("--height",`${Math.min(100,Math.max(2,minutes/(CHART_MAX_HOURS*60)*100))}%`);fill.classList.add("bar-live");}
      if(value)value.textContent=`${hours(minutes)} ч`;
    }
  }
  function attendanceCard() {
    const today=state.data.attendance.today; const liveMinutes=liveWorkedMinutes(today); const pct=Math.min(100,Math.round(liveMinutes/480*100));
    const shiftLabel=today.shift==="07"?"07:00–16:00":today.shift==="10"?"10:00–19:00":"Смена не выбрана";
    let actions="";
    if(today.state==="not_started") actions=`<label class="field"><span class="eyebrow">График смены</span><select id="shift"><option value="07">Первая смена · 07:00–16:00</option><option value="10">Вторая смена · 10:00–19:00</option></select></label><div class="actions"><button class="btn full" data-attendance="arrival">📍 Отметить приход</button></div><div class="geo-note">Время и геопозиция сохраняются в табеле.</div>`;
    else if(today.state==="working") actions=`<div class="actions"><button class="btn secondary" data-attendance="${today.break_started?"break_end":"break_start"}">${today.break_started?"↩ Вернуться":"☕ Перерыв"}</button><button class="btn danger" data-attendance="departure">Отметить уход</button></div>`;
    else if(today.state==="on_break") actions=`<div class="actions"><button class="btn secondary" data-attendance="break_end">↩ Вернуться с перерыва</button><button class="btn danger" data-attendance="departure">Отметить уход</button></div>`;
    else actions=`<div class="notice">${today.review_required?"Смена отправлена руководителю на проверку.":"Отметки за сегодня сохранены."}</div>`;
    return `<section class="card shift-card"><div class="shift-top"><div class="shift-copy"><span class="eyebrow">${today.state==="not_started"?"Рабочее время сегодня":"Текущая смена"}</span><h3>${today.state==="working"?"Вы на смене":today.state==="on_break"?"Перерыв":today.state==="finished"?"Смена завершена":"Отметьте начало дня"}</h3><p>${escape(shiftLabel)}</p>${today.arrival?`<div class="times"><span>Приход <b>${time(today.arrival)}</b></span>${today.departure?`<span>Уход <b>${time(today.departure)}</b></span>`:""}</div>`:""}</div>${today.state!=="not_started"?`<div class="ring" id="today-progress-ring" style="--progress:${pct*3.6}deg"><span id="today-progress-label">${pct}%</span></div>`:""}</div>${today.state==="working"||today.state==="on_break"?`<div class="live-time"><span>Отработано сегодня</span><strong id="today-worked-clock">${workedClock(liveMinutes)}</strong></div>`:""}${actions}</section>`;
  }
  function taskMarkup(task, compact=false) {
    const priority={urgent:"Срочно",high:"Высокий",normal:"Обычный",low:"Низкий"}[task.priority]||"Обычный";
    const status=task.completed?"Выполнено":task.blocked?"Заблокировано":task.in_progress?"В процессе":"Ожидает";
    const badge=task.completed?"done":task.blocked?"blocked":task.in_progress?"working":task.priority==="urgent"?"urgent":"";
    let action="";
    if(!task.completed) action=task.blocked?`<button class="btn secondary" data-task="${task.id}" data-action="resume">↻ Возобновить</button>`:task.in_progress?`<button class="btn" data-task="${task.id}" data-action="done">✓ Выполнено</button><button class="btn secondary" data-task="${task.id}" data-action="block">Заблокировано</button>`:`<button class="btn" data-task="${task.id}" data-action="progress">Начать работу</button>`;
    return `<article class="item"><div class="item-head"><div><h3>${escape(task.description)}</h3><p>Задание #${task.id}</p></div><span class="badge ${badge}">${status}</span></div><div class="meta"><span>${priority}</span>${task.location?`<span>⌖ ${escape(task.location)}</span>`:""}${task.due_at?`<span>◷ ${longDate(task.due_at)} · ${time(task.due_start_at)}–${time(task.due_at)}</span>`:""}${task.blocked_reason?`<span>Причина: ${escape(task.blocked_reason)}</span>`:""}</div>${action?`<div class="item-actions">${action}</div>`:""}</article>`;
  }
  function issueMarkup(issue) {
    const isAdmin=state.data.is_admin;
    let adminActions="";
    if(isAdmin&&issue.status_code!=="closed"){
      const people=state.data.admin.staff;
      adminActions=`<div class="form" style="margin-top:11px"><div class="field"><label>ОТВЕТСТВЕННЫЙ</label><select data-issue-assignee="${issue.id}">${people.map(p=>`<option value="${p.user_id}" ${p.user_id===issue.assignee_user_id?"selected":""}>${escape(p.name)}</option>`).join("")}</select></div><div class="item-actions"><button class="btn secondary" data-issue="${issue.id}" data-action="assign">Назначить</button>${issue.status_code==="assigned"?`<button class="btn" data-issue="${issue.id}" data-action="working">В работу</button>`:""}${["assigned","working"].includes(issue.status_code)?`<button class="btn" data-issue="${issue.id}" data-action="closed">Закрыть</button>`:""}</div></div>`;
    } else if(issue.assigned_to_me&&issue.status_code==="assigned"){
      adminActions=`<div class="item-actions"><button class="btn" data-issue="${issue.id}" data-action="working">Взять в работу</button><button class="btn secondary" data-issue="${issue.id}" data-action="closed">Закрыть</button></div>`;
    } else if(issue.assigned_to_me&&issue.status_code==="working"){
      adminActions=`<div class="item-actions"><button class="btn" data-issue="${issue.id}" data-action="closed">Закрыть заявку</button></div>`;
    }
    return `<article class="item"><div class="item-head"><div><h3>${escape(issue.category)} · #${issue.id}</h3><p>${escape(issue.description)}</p></div><span class="issue-state">${escape(issue.status)}</span></div><div class="meta">${issue.location?`<span>⌖ ${escape(issue.location)}</span>`:""}${issue.assigned_to_me?"<span>Ответственный: вы</span>":issue.assignee_name?`<span>Ответственный: ${escape(issue.assignee_name)}</span>`:""}</div>${adminActions}</article>`;
  }
  function homePage() {
    const d=state.data;const week=d.attendance.week;
    const today=d.attendance.today;
    const weekly=Number(week.worked_minutes||0)+(["working","on_break"].includes(today.state)&&today.arrival&&!today.departure?liveWorkedMinutes(today):0);
    return `<section class="greeting"><span class="eyebrow">${todayLabel}</span><h1>Привет, ${escape((d.name||"сотрудник").split(" ")[0])}</h1><p>Ваша смена и учёт времени — здесь.</p></section>${state.demo?`<div class="notice">Предпросмотр · отметки времени доступны при открытии через Telegram.</div>`:""}${alertCard()}<div class="section-head"><h2>Моя смена</h2><span class="pill"><i class="dot"></i> Учёт времени</span></div>${attendanceCard()}<div class="section-head"><h2>Моя неделя</h2><span class="live-label">${week.shifts} ${week.shifts===1?"смена":"смен"}</span></div>${dayChart()}<div class="stats"><div class="stat"><small>Смены<br>за 7 дней</small><strong>${week.shifts}</strong></div><div class="stat"><small>Отработано<br>за неделю</small><strong><span data-week-worked>${hours(weekly)}</span> <em>ч</em></strong></div><div class="stat"><small>Переработка<br>подтверждена</small><strong>${hours(week.overtime_minutes)} <em>ч</em></strong></div></div>`;
  }
  function tasksPage() {
    const tasks=state.data.tasks||[];
    return `<section class="page-title"><div><span class="eyebrow">Личный список</span><h1>Задания</h1><p>Назначенные вам задачи и их состояние.</p></div></section>${tasks.length?`<div class="list">${tasks.map(t=>taskMarkup(t)).join("")}</div>`:`<div class="empty"><strong>Пока нет открытых заданий</strong>Когда руководитель назначит задачу, она появится здесь.</div>`}`;
  }
  function issuesPage() {
    const issues=state.data.issues||[];
    return `<section class="page-title spread"><div><span class="eyebrow">Склад · обращения</span><h1>Заявки</h1><p>Отчёты о проблемах и их статус.</p></div><button class="btn" id="new-issue">＋ Создать</button></section>${issues.length?`<div class="list">${issues.map(issueMarkup).join("")}</div>`:`<div class="empty"><strong>Заявок пока нет</strong>Сообщите о повреждении, недостаче, поломке или проблеме безопасности.</div>`}`;
  }
  function teamPage() {
    const admin=state.data.admin;
    const reviewCards=(admin.reviews||[]).map(review=>`<article class="staff"><div class="staff-avatar">!</div><div class="staff-copy"><strong>${escape(review.name)}</strong><small>${escape(review.work_date)} · ${time(review.arrival)}–${time(review.departure)} · ${hours(review.worked_minutes)} ч · нет отметки перерыва</small></div><button class="btn secondary" data-review="${review.user_id}" data-date="${review.work_date}">Проверить</button></article>`).join("");
    return `<section class="page-title"><div><span class="eyebrow">Руководитель</span><h1>Команда</h1><p>Состояние смен и управление работой.</p></div></section><div class="admin-card"><strong>Панель руководителя</strong><p>Ключевые отметки, открытые проверки и быстрые действия.</p></div><div class="stats"><div class="stat"><small>Сотрудники</small><strong>${admin.staff.length}</strong></div><div class="stat"><small>Требуют проверки</small><strong>${admin.pending_reviews}</strong></div><div class="stat"><small>Мои задачи</small><strong>${state.data.tasks.filter(t=>!t.completed).length}</strong></div></div><div class="section-head"><h2>Действия</h2></div><div class="quick-grid"><button class="quick" id="create-task"><span>＋</span>Создать задание</button><button class="quick" id="broadcast"><span>↗</span>Сообщение команде</button><button class="quick" data-go="issues"><span>◇</span>Открытые заявки</button><button class="quick" id="export"><span>⇩</span>Выгрузить Excel</button></div>${admin.pending_reviews?`<div class="section-head"><h2>Нужна проверка</h2></div><div class="staff-list">${reviewCards}</div>`:""}<div class="section-head"><h2>Смена сегодня</h2><button class="text-button" data-refresh>Обновить</button></div><div class="staff-list">${admin.staff.map(person=>`<article class="staff"><div class="staff-avatar">${initials(person.name)}</div><div class="staff-copy"><strong>${escape(person.name)}</strong><small>${person.arrival?`Приход ${time(person.arrival)} · смена ${person.shift||"—"}`:"Пока без отметки"}${person.departure?` · уход ${time(person.departure)}`:""}</small></div><i class="status-dot ${person.arrival&&!person.departure?"on":""}"></i></article>`).join("")}</div>`;
  }
  function draw() {
    if(!state.data)return;
    document.getElementById("profile").textContent=initials(state.data.name);
    state.page="home";
    app.innerHTML=homePage();
    document.querySelectorAll("[data-go]").forEach(node=>node.onclick=()=>setPage(node.dataset.go));
    document.querySelectorAll("[data-refresh]").forEach(node=>node.onclick=refresh);
    app.querySelectorAll("[data-attendance]").forEach(node=>node.onclick=()=>attendance(node.dataset.attendance));
    app.querySelectorAll("[data-task]").forEach(node=>node.onclick=()=>taskAction(node.dataset.task,node.dataset.action));
    app.querySelectorAll("[data-issue]").forEach(node=>node.onclick=()=>issueAction(node.dataset.issue,node.dataset.action));
    app.querySelectorAll("[data-review]").forEach(node=>node.onclick=()=>reviewAttendance(node.dataset.date,node.dataset.review));
    document.getElementById("new-issue")?.addEventListener("click",issueForm);
    document.getElementById("create-task")?.addEventListener("click",taskForm);
    document.getElementById("broadcast")?.addEventListener("click",broadcastForm);
    document.getElementById("export")?.addEventListener("click",exportForm);
  }
  function geolocate() {
    return new Promise((resolve,reject)=>{
      if(!navigator.geolocation)return reject(new Error("Это устройство не поддерживает геолокацию."));
      navigator.geolocation.getCurrentPosition(pos=>resolve({latitude:pos.coords.latitude,longitude:pos.coords.longitude}),
        error=>reject(new Error(error.code===1?"Разрешите доступ к геолокации в Telegram.":"Не удалось получить координаты. Проверьте GPS и попробуйте ещё раз.")),
        {enableHighAccuracy:true,timeout:15000,maximumAge:0});
    });
  }
  async function attendance(action) {
    if(state.demo){showToast("В демо-режиме отметки не сохраняются.");return;}
    const payload={action};
    if(action==="arrival"){payload.shift=document.getElementById("shift")?.value||"07";try{Object.assign(payload,await geolocate());}catch(error){showToast(error.message);return;}}
    if(action==="departure"){try{Object.assign(payload,await geolocate());}catch(error){showToast(error.message);return;}}
    try{state.data=await api("/api/attendance",{method:"POST",body:JSON.stringify(payload)}).then(r=>r.dashboard);showToast(action==="arrival"?"Приход отмечен":action==="departure"?"Уход отмечен":"Статус перерыва обновлён");draw();}
    catch(error){showToast(error.message);}
  }
  async function taskAction(id,action) {
    if(state.demo){showToast("В демо-режиме задание не изменится.");return;}
    let payload={action};
    if(action==="block"){
      showModal("Заблокировать задание",`<form class="form" id="block-form"><div class="field"><label>ЧТО МЕШАЕТ?</label><textarea name="reason" placeholder="Например: ожидаю запчасть или доступ к зоне" required minlength="3"></textarea></div><button class="btn danger full" type="submit">Сохранить блокировку</button></form>`,dialog=>{
        dialog.querySelector("#block-form").onsubmit=async event=>{event.preventDefault();try{const result=await api(`/api/tasks/${id}`,{method:"POST",body:JSON.stringify({action,reason:event.currentTarget.reason.value})});modal.close();state.data=result.dashboard;showToast("Блокировка добавлена.");draw();}catch(error){showToast(error.message);}};
      });
      return;
    }
    try{const result=await api(`/api/tasks/${id}`,{method:"POST",body:JSON.stringify(payload)});state.data=result.dashboard;showToast(action==="done"?"Задание отмечено выполненным":"Статус обновлён");draw();}
    catch(error){showToast(error.message);}
  }
  async function issueAction(id,action) {
    if(state.demo){showToast("Изменения доступны после подключения сервера.");return;}
    const payload={action};
    if(action==="assign")payload.assignee=Number(app.querySelector(`[data-issue-assignee="${id}"]`)?.value);
    try{const result=await api(`/api/issues/${id}`,{method:"POST",body:JSON.stringify(payload)});state.data=result.dashboard;showToast(action==="closed"?"Заявка закрыта":"Статус заявки обновлён");draw();}
    catch(error){showToast(error.message);}
  }
  async function reviewAttendance(date,userId) {
    if(state.demo){showToast("Проверка табеля доступна в рабочей версии.");return;}
    try{const result=await api(`/api/reviews/${date}`,{method:"POST",body:JSON.stringify({user_id:Number(userId)})});state.data=result.dashboard;showToast("Запись табеля подтверждена");draw();}
    catch(error){showToast(error.message);}
  }
  function issueForm() {
    if(state.demo){showToast("Форма будет доступна после подключения рабочего сервера.");return;}
    const types=[["damage","Повреждение"],["shortage","Недостача"],["equipment","Поломка техники"],["dispatch","Задержка отгрузки"],["safety","Вопрос безопасности"],["other","Другое"]];
    showModal("Новая заявка",`<form class="form" id="issue-form"><div class="field"><label>ТИП ПРОБЛЕМЫ</label><select name="category" required>${types.map(([v,l])=>`<option value="${v}">${l}</option>`).join("")}</select></div><div class="field"><label>ЧТО СЛУЧИЛОСЬ?</label><textarea name="description" placeholder="Опишите ситуацию подробнее" required minlength="4"></textarea></div><div class="field"><label>ЗОНА / РЯД / ЗАКАЗ</label><input name="location" placeholder="Например: ряд 12, заказ 4831"></div><div class="field"><label>ФОТО</label><input name="photo" type="file" accept="image/*"><span class="file-note">Можно приложить одно фото, до 8 МБ.</span></div><button class="btn full" type="submit">Отправить заявку</button></form>`,dialog=>{
      dialog.querySelector("#issue-form").onsubmit=async e=>{e.preventDefault();const form=e.currentTarget;const photo=form.photo.files[0];if(photo&&photo.size>8*1024*1024){showToast("Фото должно быть меньше 8 МБ.");return;}const image=photo?await new Promise(resolve=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.readAsDataURL(photo);}):null;const body={category:form.category.value,description:form.description.value,location:form.location.value,image};try{await api("/api/issues",{method:"POST",body:JSON.stringify(body)});modal.close();await refresh();showToast("Заявка отправлена ответственным.");}catch(error){showToast(error.message);}};
    });
  }
  function taskForm() {
    if(state.demo){showToast("Создание задач доступно после подключения сервера.");return;}
    const staff=state.data.admin?.staff||[];
    showModal("Новое задание",`<form class="form" id="task-form"><div class="field"><label>ЗАДАНИЕ</label><textarea name="description" placeholder="Что необходимо сделать?" required minlength="3"></textarea></div><div class="field"><label>ИСПОЛНИТЕЛЬ</label><select name="assignee" required>${staff.map(p=>`<option value="${p.user_id}">${escape(p.name)}</option>`).join("")}</select></div><div class="field"><label>ПРИОРИТЕТ</label><select name="priority"><option value="normal">Обычный</option><option value="urgent">Срочно</option><option value="high">Высокий</option><option value="low">Низкий</option></select></div><div class="field"><label>ДЕНЬ</label><input name="date" type="date" min="${new Date().toLocaleDateString("en-CA")}"></div><div class="field"><label>ВРЕМЯ</label><select name="interval"><option value="">Без срока</option><option>07:00-09:00</option><option>09:00-11:00</option><option>11:00-13:00</option><option>13:00-15:00</option><option>15:00-17:00</option><option>17:00-19:00</option><option>07:00-19:00</option></select></div><div class="field"><label>ЗОНА / ЗАКАЗ</label><input name="location" placeholder="Например, ряд 11–12"></div><button class="btn full" type="submit">Назначить задание</button></form>`,dialog=>{
      dialog.querySelector("#task-form").onsubmit=async e=>{e.preventDefault();const form=e.currentTarget;try{await api("/api/tasks",{method:"POST",body:JSON.stringify({description:form.description.value,assignee:Number(form.assignee.value),priority:form.priority.value,date:form.date.value,interval:form.interval.value,location:form.location.value})});modal.close();await refresh();showToast("Задание опубликовано.");}catch(error){showToast(error.message);}};
    });
  }
  function broadcastForm() {
    showModal("Сообщение сотрудникам",`<form class="form" id="broadcast-form"><div class="field"><label>ТЕКСТ ОБЪЯВЛЕНИЯ</label><textarea name="text" placeholder="Напишите важную информацию для команды" required minlength="3"></textarea></div><button class="btn full" type="submit">Опубликовать в группе</button></form>`,dialog=>{
      dialog.querySelector("#broadcast-form").onsubmit=async e=>{e.preventDefault();try{await api("/api/broadcast",{method:"POST",body:JSON.stringify({text:e.currentTarget.text.value})});modal.close();showToast("Сообщение опубликовано.");}catch(error){showToast(error.message);}};
    });
  }
  function exportForm() {
    const now=new Date();const month=now.toLocaleDateString("en-CA").slice(0,7);const first=`${month}-01`;const last=now.toLocaleDateString("en-CA");
    showModal("Выгрузка табеля",`<form class="form" id="export-form"><div class="field"><label>С</label><input type="date" name="from" value="${first}" required></div><div class="field"><label>ПО</label><input type="date" name="to" value="${last}" required></div><button class="btn full" type="submit">Скачать Excel</button></form>`,dialog=>{
      dialog.querySelector("#export-form").onsubmit=async e=>{e.preventDefault();const from=e.currentTarget.from.value,to=e.currentTarget.to.value;try{const response=await fetch(`${apiBase}/api/export?from=${encodeURIComponent(from)}&to=${encodeURIComponent(to)}`,{headers:{"X-Telegram-Init-Data":tg?.initData||""}});if(!response.ok){let result={};try{result=await response.json();}catch{}throw new Error(result.error||"Не удалось подготовить файл.");}const blob=await response.blob();const url=URL.createObjectURL(blob);const link=document.createElement("a");link.href=url;link.download=`attendance_${from}_${to}.xlsx`;link.click();URL.revokeObjectURL(url);modal.close();showToast("Excel готов.");}catch(error){showToast(error.message);}};
    });
  }
  document.querySelectorAll(".nav-item").forEach(node=>node.onclick=()=>setPage(node.dataset.page));
  document.getElementById("profile").onclick=()=>showModal("Профиль сотрудника",`<div class="spread"><div><span class="eyebrow">ФИО</span><p><strong>${escape(state.data?.name||"Сотрудник")}</strong></p></div><span class="pill">${state.data?.is_admin?"Руководитель":"Сотрудник"}</span></div><div class="divider"></div><p class="file-note">Учётные данные связаны с Telegram-аккаунтом. Для изменения ФИО откройте чат с ботом и отправьте /name.</p>`);
  if(tg){document.body.classList.add("telegram-app");try{tg.ready();tg.expand();tg.setHeaderColor?.("#0b1220");tg.setBackgroundColor?.("#0b1220");tg.requestFullscreen?.();}catch{}}
  refresh().then(()=>{if(state.data&&!state.data.registered){app.innerHTML=`<div class="empty"><strong>Сначала активируйте бота</strong>Откройте личный чат с ботом, отправьте /start и укажите ФИО. После этого рабочий кабинет будет доступен здесь.</div>`;}});
  setInterval(()=>{if(document.visibilityState==="visible")updateLiveUi();},1000);
  setInterval(()=>{if(document.visibilityState==="visible"&&!state.demo)refresh();},30_000);
  tg?.onEvent?.("activated",()=>{if(!state.demo)refresh();});
})();
