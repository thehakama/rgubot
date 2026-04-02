import telebot
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton, ReplyKeyboardMarkup, KeyboardButton
import pandas as pd
import datetime
import time
import requests
import urllib3
import sqlite3
import os
import glob
from threading import Thread
from bs4 import BeautifulSoup
import urllib.parse

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- настройки ---
BOT_TOKEN = '' # вставьте токен бота
bot = telebot.TeleBot(BOT_TOKEN, threaded=False)

ADMIN_ID = 0 # вместо 0 вставьте свой ID
SCHEDULE_PAGE_URL = "https://rguk.ru/students/schedule/"
SCHEDULES_DIR = 'schedules_folder'

schedule_db = {}
group_to_file = {}
is_updating = False


# --- вспомогательные функции ---

def smart_send(chat_id, text, **kwargs):
    if isinstance(text, str):
        text = text.lower()
    return bot.send_message(chat_id, text, **kwargs)


def log_to_admin(text):
    print(text.lower(), flush=True)
    try:
        smart_send(ADMIN_ID, f"<code>[system]</code> {text}", parse_mode='HTML')
    except:
        pass


def get_update_time_global():
    files = glob.glob(os.path.join(SCHEDULES_DIR, "*.xlsx"))
    if not files: return ""
    latest = max(os.path.getmtime(f) for f in files)
    dt = datetime.datetime.fromtimestamp(latest)
    return f"🕒 база обновлена: {dt.strftime('%d.%m %H:%M')}"


def get_target_date():
    """Возвращает (дата, флаг_завтра)"""
    now = datetime.datetime.now()
    if now.hour >= 21:
        return now.date() + datetime.timedelta(days=1), True
    return now.date(), False


# --- скрейпер ---

def get_all_schedule_links():
    links = set()
    try:
        response = requests.get(SCHEDULE_PAGE_URL, timeout=20, verify=False)
        if response.status_code == 200:
            soup = BeautifulSoup(response.text, 'html.parser')
            for a in soup.find_all('a', href=True):
                href = a['href']
                if 'view.officeapps.live.com' in href:
                    params = urllib.parse.parse_qs(urllib.parse.urlparse(href).query)
                    actual_url = params['src'][0] if 'src' in params else None
                else:
                    actual_url = urllib.parse.urljoin(SCHEDULE_PAGE_URL, href)
                if actual_url and actual_url.lower().endswith('.xlsx') and 'курс' in urllib.parse.unquote(
                        actual_url.lower()):
                    links.add(actual_url)
        return list(links)
    except Exception as e:
        log_to_admin(f"ошибка скрейпинга: {e}")
        return []


# --- работа с бд ---

def init_db():
    conn = sqlite3.connect('users_vuz.db')
    cur = conn.cursor()
    cur.execute('''CREATE TABLE IF NOT EXISTS users
                   (
                       user_id
                       INTEGER
                       PRIMARY
                       KEY,
                       group_name
                       TEXT
                   )''')
    conn.commit()
    conn.close()


def set_user_group(user_id, group_name):
    conn = sqlite3.connect('users_vuz.db')
    cur = conn.cursor()
    cur.execute("REPLACE INTO users (user_id, group_name) VALUES (?, ?)", (user_id, group_name.lower()))
    conn.commit()
    conn.close()


def get_user_group(user_id):
    conn = sqlite3.connect('users_vuz.db')
    cur = conn.cursor()
    cur.execute("SELECT group_name FROM users WHERE user_id = ?", (user_id,))
    res = cur.fetchone()
    conn.close()
    return res[0] if res else None


def get_all_users():
    conn = sqlite3.connect('users_vuz.db')
    cur = conn.cursor()
    cur.execute("SELECT user_id FROM users")
    res = cur.fetchall()
    conn.close()
    return [r[0] for r in res]


# --- загрузка и чтение таблиц ---

def load_from_local():
    global schedule_db, group_to_file, is_updating
    is_updating = True
    temp_db, temp_mapping = {}, {}
    files = glob.glob(os.path.join(SCHEDULES_DIR, "*.xlsx"))
    if not files:
        is_updating = False
        return False
    log_to_admin(f"📂 загрузка данных из {len(files)} файлов...")
    for filepath in files:
        try:
            xls = pd.ExcelFile(filepath, engine='openpyxl')
            for sheet in xls.sheet_names:
                try:
                    df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)
                    mask = df_raw.apply(lambda r: r.astype(str).str.contains('день недели', case=False, na=False).any(),
                                        axis=1)
                    if not mask.any(): continue
                    h_idx = df_raw[mask].index[0]
                    df = pd.read_excel(xls, sheet_name=sheet, header=h_idx)
                    df = df.dropna(how='all', axis=1)
                    d_col = df.columns[0]
                    df[d_col] = df[d_col].astype(str).str.strip().str.upper()
                    df.loc[~df[d_col].isin(['ПН', 'ВТ', 'СР', 'ЧТ', 'ПТ', 'СБ']), d_col] = None
                    df[d_col] = df[d_col].ffill()
                    group_key = sheet.strip().lower()
                    temp_db[group_key], temp_mapping[group_key] = df, filepath
                except:
                    continue
        except:
            continue
    if temp_db:
        schedule_db, group_to_file = temp_db, temp_mapping
        log_to_admin(f"🏁 база обновлена! групп: {len(schedule_db)}")
    is_updating = False
    return True


def download_schedules():
    global is_updating, schedule_db, group_to_file
    is_updating = True
    log_to_admin("🔄 запуск полного обновления базы...")
    schedule_db.clear()
    group_to_file.clear()
    for f in glob.glob(os.path.join(SCHEDULES_DIR, "*.xlsx")):
        try:
            os.remove(f)
        except:
            pass
    xlsx_urls = get_all_schedule_links()
    for url in xlsx_urls:
        filename = urllib.parse.unquote(url.split('/')[-1])
        try:
            resp = requests.get(url, timeout=25, verify=False)
            if resp.status_code == 200:
                with open(os.path.join(SCHEDULES_DIR, filename), 'wb') as f:
                    f.write(resp.content)
        except:
            continue
    load_from_local()


def midnight_updater():
    while True:
        now = datetime.datetime.now()
        target = datetime.datetime.combine(now.date() + datetime.timedelta(days=1), datetime.time(0, 0, 5))
        time.sleep((target - now).total_seconds())
        download_schedules()


# --- логика расписания ---

def get_update_time(group_key):
    try:
        path = group_to_file.get(group_key.lower())
        if path and os.path.exists(path):
            dt = datetime.datetime.fromtimestamp(os.path.getmtime(path))
            return f"🕒 данные от: {dt.strftime('%d.%m %H:%M')}"
    except:
        pass
    return ""


def get_lesson_number(time_str):
    t = str(time_str).replace(' ', '').replace('.', ':')
    m = {"09:15": "1️⃣", "09:10": "1️⃣", "10:50": "2️⃣", "12:25": "3️⃣", "12:50": "3️⃣", "14:25": "4️⃣", "14:30": "4️⃣",
         "16:05": "5️⃣", "16:10": "5️⃣", "17:40": "6️⃣", "17:50": "6️⃣", "19:05": "7️⃣", "19:25": "7️⃣", "20:30": "8️⃣",
         "21:00": "8️⃣"}
    for s, e in m.items():
        if t.startswith(s): return f"{e} пара"
    return "🔹 пара"


def get_week_type(date):
    ref = datetime.date(2026, 3, 23)
    diff = (date - datetime.timedelta(days=date.weekday()) - (ref - datetime.timedelta(days=ref.weekday()))).days // 7
    return "нечетная" if diff % 2 == 0 else "четная"


def generate_text(group, date):
    df = schedule_db.get(group.lower())
    if df is None: return "группа не найдена."
    wt, d_names, d_shorts = get_week_type(date), {0: 'понедельник', 1: 'вторник', 2: 'среда', 3: 'четверг',
                                                  4: 'пятница', 5: 'суббота', 6: 'воскресенье'}, {0: 'ПН', 1: 'ВТ',
                                                                                                  2: 'СР', 3: 'ЧТ',
                                                                                                  4: 'ПТ', 5: 'СБ'}
    header = f"📅 {d_names[date.weekday()]}, {date.strftime('%d.%m.%Y')}\n🔄 {wt} неделя\nгруппа: {group}\n\n"
    footer = f"\n\n<i>{get_update_time(group)}</i>"
    if date.weekday() == 6: return (header + "🎉 выходной!" + footer).lower()
    day_df = df[df[df.columns[0]] == d_shorts.get(date.weekday())]
    if day_df.empty: return (header + "🏖 пар нет." + footer).lower()

    lessons = []
    for _, row in day_df.iterrows():
        try:
            tm = str(row.iloc[2]).strip()
            if len(tm) < 5 or 'nan' in tm.lower(): continue
            if wt == "нечетная":
                sub, tea, room, tp = row.iloc[6], row.iloc[5], row.iloc[3], row.iloc[4]
            else:
                sub, tea, tp, room = row.iloc[7], row.iloc[8], row.iloc[9], row.iloc[10]
            if pd.isna(sub) or not str(sub).strip(): continue

            # Убираем .0 у аудитории
            r_str = str(room).strip() if not pd.isna(room) else ""
            if r_str.endswith('.0'): r_str = r_str[:-2]

            lessons.append({'time': tm, 'num': get_lesson_number(tm), 'sub': str(sub).strip(),
                            'tea': str(tea).strip() if not pd.isna(tea) else "",
                            'room': r_str,
                            'type': str(tp).strip() if not pd.isna(tp) else ""})
        except:
            continue

    merged = []
    can_m = True
    for c in lessons:
        if not merged: merged.append(c); continue
        p = merged[-1]
        if p['sub'] == c['sub'] and p['room'] == c['room'] and not p['num'].startswith("🔹") and c['num'].startswith(
                "🔹") and can_m:
            p['time'] = f"{p['time'].split('-')[0]}-{c['time'].split('-')[1] if '-' in c['time'] else c['time']}"
            can_m = False
        else:
            merged.append(c)
            can_m = True

    if not merged: return (header + "🏖 пар нет." + footer).lower()
    res = ""
    for l in merged:
        res += f"{l['num']} ({l['time']})\n📚 <b>{l['sub']}</b>\n"
        if l['type']: res += f"  📝 {l['type']}\n"
        if l['tea']:  res += f"  👨‍🏫 {l['tea']}\n"
        if l['room']: res += f"  🚪 {l['room']}\n"
        res += "\n"
    return (header + res.strip() + footer).lower()


def generate_teacher_text(teacher_full_name, date):
    wt, d_shorts, d_names = get_week_type(date), {0: 'ПН', 1: 'ВТ', 2: 'СР', 3: 'ЧТ', 4: 'ПТ', 5: 'СБ'}, {
        0: 'понедельник', 1: 'вторник', 2: 'среда', 3: 'четверг', 4: 'пятница', 5: 'суббота', 6: 'воскресенье'}
    all_merged_lessons = []
    for gr, df in schedule_db.items():
        day_df = df[df[df.columns[0]] == d_shorts.get(date.weekday())]
        group_lessons = []
        for _, row in day_df.iterrows():
            try:
                if wt == "нечетная":
                    tea, sub, room, tp = row.iloc[5], row.iloc[6], row.iloc[3], row.iloc[4]
                else:
                    tea, sub, tp, room = row.iloc[8], row.iloc[7], row.iloc[9], row.iloc[10]
                if str(tea).strip() != teacher_full_name: continue
                tm = str(row.iloc[2]).strip()
                if len(tm) < 5: continue

                # Убираем .0 у аудитории
                r_str = str(room).strip()
                if r_str.endswith('.0'): r_str = r_str[:-2]

                group_lessons.append(
                    {'time': tm, 'num': get_lesson_number(tm), 'sub': str(sub).strip(), 'room': r_str,
                     'type': str(tp).strip(), 'group': gr})
            except:
                continue
        merged_grp = []
        can_m = True
        for c in group_lessons:
            if not merged_grp: merged_grp.append(c); continue
            p = merged_grp[-1]
            if p['sub'] == c['sub'] and p['room'] == c['room'] and not p['num'].startswith("🔹") and c['num'].startswith(
                    "🔹") and can_m:
                p['time'] = f"{p['time'].split('-')[0]}-{c['time'].split('-')[1] if '-' in c['time'] else c['time']}"
                can_m = False
            else:
                merged_grp.append(c)
                can_m = True
        all_merged_lessons.extend(merged_grp)
    header = f"👨‍🏫 <b>{teacher_full_name}</b>\n📅 {d_names[date.weekday()]}, {date.strftime('%d.%m.%Y')}\n🔄 {wt} неделя\n\n"
    footer = f"\n\n<i>{get_update_time_global()}</i>"
    if not all_merged_lessons: return (header + "занятий не найдено." + footer).lower()
    grouped = {}
    for m in all_merged_lessons:
        key = (m['time'], m['num'], m['sub'], m['room'], m['type'])
        if key not in grouped: grouped[key] = set()
        grouped[key].add(m['group'])
    flat = sorted(
        [{'time': k[0], 'num': k[1], 'sub': k[2], 'room': k[3], 'type': k[4], 'groups': sorted(list(g))} for k, g in
         grouped.items()], key=lambda x: x['time'])
    res = ""
    for l in flat:
        res += f"{l['num']} ({l['time']}) — гр. {', '.join(l['groups'])}\n📚 <b>{l['sub']}</b>\n"
        if l['type']: res += f"  📝 {l['type']}\n"
        if l['room']: res += f"  🚪 {l['room']}\n"
        res += "\n"
    return (header + res.strip() + footer).lower()


# --- клавиатуры ---

def main_kb():
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.row(KeyboardButton("📅 моё расписание"))
    kb.row(KeyboardButton("👩‍🎓 расписание преподавателя"), KeyboardButton("🔄 сменить группу"))
    return kb


def cancel_kb():
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(KeyboardButton("❌ отмена"))
    return kb


def nav_kb(target, date, is_teacher=False):
    kb = InlineKeyboardMarkup()
    p = "t" if is_teacher else "d"
    kb.row(InlineKeyboardButton("⬅️", callback_data=f"{p}|{target}|{date - datetime.timedelta(days=1)}"),
           InlineKeyboardButton("➡️", callback_data=f"{p}|{target}|{date + datetime.timedelta(days=1)}"))
    return kb

@bot.message_handler(func=lambda m: is_updating)
def bot_blocked(m):
    smart_send(m.chat.id, "⏳ идет обновление базы данных. пожалуйста, подождите...")

# --- админ команды ---

@bot.message_handler(commands=['info'])
def admin_info(m):
    if m.from_user.id != ADMIN_ID: return
    files = os.listdir(SCHEDULES_DIR) if os.path.exists(SCHEDULES_DIR) else []
    f_text = "\n".join([f"📄 {f}" for f in files]) if files else "пусто"
    text = (
        f"📊 <b>инфо:</b>\n👥 юзеров: {len(get_all_users())}\n📚 групп: {len(schedule_db)}\n\n📁 <b>файлы:</b>\n{f_text}")
    bot.send_message(m.chat.id, text, parse_mode='HTML')

@bot.message_handler(commands=['achtung'])
def admin_broadcast(m):
    if m.from_user.id == ADMIN_ID:
        text = m.text.replace('/achtung', '').strip()
        if not text:
            bot.send_message(m.chat.id, "ты не ввел текст для рассылки. напиши так: /achtung всем привет")
            return

        users = get_all_users()
        success_count = 0
        bot.send_message(m.chat.id, f"начинаю рассылку для {len(users)} пользователей...")

        for user_id in users:
            try:
                bot.send_message(user_id, text, parse_mode='Markdown')
                success_count += 1
                time.sleep(0.05)
            except Exception:
                pass

        bot.send_message(m.chat.id, f"✅ рассылка завершена. доставлено: {success_count} из {len(users)}")
    else:
        bot.send_message(m.chat.id, "⛔️ у вас нет прав на использование этой команды.")

@bot.message_handler(commands=['update'])
def admin_update(m):
    if m.from_user.id == ADMIN_ID:
        smart_send(m.chat.id, "🔄 запуск обновления...")
        Thread(target=download_schedules, daemon=True).start()

# --- обработчики ---

@bot.message_handler(func=lambda m: m.text == "👩‍🎓 расписание преподавателя")
def teacher_search_start(m):
    msg = smart_send(m.chat.id, "напиши фамилию преподавателя:", reply_markup=cancel_kb())
    bot.register_next_step_handler(msg, teacher_name_filter)


def teacher_name_filter(m):
    if m.text == "❌ отмена":
        smart_send(m.chat.id, "поиск отменен.", reply_markup=main_kb())
        return
    q = m.text.strip().lower()
    if q == "преподаватель кафедры":
        smart_send(m.chat.id, "не найден.", reply_markup=main_kb())
        return
    if len(q) < 3:
        smart_send(m.chat.id, "минимум 3 буквы.", reply_markup=cancel_kb())
        bot.register_next_step_handler(m, teacher_name_filter)
        return
    found = set()
    for df in schedule_db.values():
        for i in [5, 8]:
            try:
                for n in df.iloc[:, i].dropna().unique():
                    if q in str(n).lower(): found.add(str(n).strip())
            except:
                continue
    if not found:
        smart_send(m.chat.id, "не найден.", reply_markup=main_kb())
    elif len(found) > 1:
        kb = InlineKeyboardMarkup()
        for t in sorted(list(found))[:10]: kb.add(InlineKeyboardButton(t, callback_data=f"teach_sel|{t}"))
        smart_send(m.chat.id, "найдено несколько. выбери:", reply_markup=cancel_kb())
        smart_send(m.chat.id, "варианты:", reply_markup=kb)
        bot.register_next_step_handler(m, teacher_name_filter)
    else:
        bot.clear_step_handler_by_chat_id(m.chat.id)
        smart_send(m.chat.id, "преподаватель найден:", reply_markup=main_kb())
        date, is_tom = get_target_date()
        prefix = "⚠️ показывается расписание на завтра\n\n" if is_tom else ""
        text = prefix + generate_teacher_text(list(found)[0], date)
        smart_send(m.chat.id, text, parse_mode='HTML', reply_markup=nav_kb(list(found)[0], date, True))


@bot.callback_query_handler(func=lambda c: c.data.startswith('teach_sel|'))
def teacher_sel_callback(c):
    bot.answer_callback_query(c.id)
    bot.clear_step_handler_by_chat_id(c.message.chat.id)
    name = c.data.split('|')[1]
    smart_send(c.message.chat.id, "расписание выбрано.", reply_markup=main_kb())
    date, is_tom = get_target_date()
    prefix = "⚠️ показывается расписание на завтра\n\n" if is_tom else ""
    text = prefix + generate_teacher_text(name, date)
    smart_send(c.message.chat.id, text, parse_mode='HTML', reply_markup=nav_kb(name, date, True))


@bot.message_handler(func=lambda m: m.text == "🔄 сменить группу")
def change_grp(m):
    msg = smart_send(m.chat.id, "напиши название новой группы:", reply_markup=cancel_kb())
    bot.register_next_step_handler(msg, handle_group_input)


def handle_group_input(m):
    if m.text == "❌ отмена":
        smart_send(m.chat.id, "отменено.", reply_markup=main_kb())
        return
    text = m.text.strip().lower()
    found = next((k for k in schedule_db if k.replace("-", "") == text.replace("-", "")), None)
    if found:
        set_user_group(m.from_user.id, found)
        smart_send(m.chat.id, f"✅ группа {found} сохранена!", reply_markup=main_kb())
        date, is_tom = get_target_date()
        prefix = "⚠️ показывается расписание на завтра\n\n" if is_tom else ""
        text = prefix + generate_text(found, date)
        smart_send(m.chat.id, text, parse_mode='HTML', reply_markup=nav_kb(found, date))
    else:
        smart_send(m.chat.id, "группа не найдена. попробуй еще раз через меню.", reply_markup=main_kb())


@bot.message_handler(func=lambda m: m.text == "📅 моё расписание")
def my_sched(m):
    g = get_user_group(m.from_user.id)
    if not g:
        smart_send(m.chat.id, "сначала выбери группу!")
        return
    date, is_tom = get_target_date()
    prefix = "⚠️ показывается расписание на завтра\n\n" if is_tom else ""
    text = prefix + generate_text(g, date)
    smart_send(m.chat.id, text, parse_mode='HTML', reply_markup=nav_kb(g, date))


@bot.callback_query_handler(func=lambda c: c.data.startswith(('d|', 't|')))
def nav_cb_handler(c):
    m, t, d_s = c.data.split('|')
    date = datetime.datetime.strptime(d_s, '%Y-%m-%d').date()
    text = generate_text(t, date) if m == 'd' else generate_teacher_text(t, date)
    try:
        bot.edit_message_text(text.lower(), c.message.chat.id, c.message.message_id,
                              reply_markup=nav_kb(t, date, m == 't'), parse_mode='HTML')
    except:
        pass


@bot.message_handler(commands=['start'])
def start(m):
    msg = (f"привет! 👋\n\nэтот бот показывает расписание для студентов РГУ им. Косыгина.\n\n"
           f"просто <b>напиши название своей группы</b> (например: эби-124) и я тебя запомню!").lower()
    bot.send_message(m.chat.id, msg, parse_mode='HTML', reply_markup=main_kb())


@bot.message_handler(func=lambda m: True)
def last_handle(m):
    handle_group_input(m)


if __name__ == '__main__':
    init_db()
    if not os.path.exists(SCHEDULES_DIR): os.makedirs(SCHEDULES_DIR)
    load_from_local()
    Thread(target=midnight_updater, daemon=True).start()
    bot.polling(none_stop=True)