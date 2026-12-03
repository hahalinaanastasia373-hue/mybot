import os
import re
import html
import logging
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer
from datetime import datetime
import openpyxl
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
Application, CommandHandler, ContextTypes,
CallbackQueryHandler, MessageHandler, filters
)
======================= CONFIG =======================
Токен ТОЛЬКО из переменной окружения — не хардкодим!
TOKEN = os.environ["TELEGRAM_TOKEN"] 
export TELEGRAM_TOKEN="9238378464:AAGJ912qvhI7gVFkw_femIpBRSAqJ-0bqM8"
EXCEL_PATH = "Мониторинг.xlsx"
SHEET_NAME = "мониторинг"
Telegram ID исполнителей (ЗАМЕНИТЕ НА РЕАЛЬНЫЕ)
USERS = {
"Малиновский Д.С.": 8893744433,
"Шейко А.Г.": 8923409204,
"Маскаленчик А.Э.": 731881402,
"Хахалина А.С.": 8744295897,
}
CHIEF_ID = 8656941302  # ID начальника
MY_ID = 8744295897     # Ваш ID
======================================================
logging.basicConfig(
format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
level=logging.INFO,
)
log = logging.getLogger(name)
---------- Чтение Excel ----------
def read_tasks():
if not os.path.exists(EXCEL_PATH):
return []
try:
wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
if SHEET_NAME not in wb.sheetnames:
log.error("Лист '%s' не найден!", SHEET_NAME)
return []
    ws = wb[SHEET_NAME]
    tasks = []

    # min_row=3: 1-я строка скрытая/пустая, 2-я — заголовки
    for idx, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        if not row or not row[0]:
            continue

        project_raw = row[0]
        department = str(row[2]).strip() if len(row) > 2 and row[2] else "Без отдела"
        task_text = row[3] if len(row) > 3 else None
        deadline = row[6] if len(row) > 6 else None
        assignee = row[8] if len(row) > 8 else None
        status = row[10] if len(row) > 10 else None

        if not project_raw or not task_text:
            continue

        project = re.sub(r"\.xlsx$", "", str(project_raw)).strip()
        task_clean = str(task_text).strip().replace("\n", " ")

        task_key = f"{project}||{task_clean}"

        if isinstance(deadline, datetime):
            deadline_str = deadline.strftime("%d.%m.%Y")
        else:
            deadline_str = str(deadline).strip() if deadline else "—"

        tasks.append({
            "row": idx,
            "key": task_key,
            "department": department,
            "project": project,
            "task": task_clean,
            "deadline": deadline_str,
            "assignee": str(assignee).strip() if assignee else "",
            "status": str(status).strip() if status else "",
        })

    log.info("Успешно прочитано задач: %d", len(tasks))
    return tasks
except Exception as e:
    log.error("Ошибка чтения Excel: %s", e)
    return []
---------- Обновление статуса в Excel (по ключу) ----------
def update_excel_status_by_key(task_key, new_status):
try:
wb = openpyxl.load_workbook(EXCEL_PATH)
ws = wb[SHEET_NAME]
# min_row=3 — как в read_tasks, чтобы не цеплять заголовки
for idx, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
if len(row) > 3 and row[0] and row[3]:
proj = re.sub(r".xlsx$", "", str(row[0])).strip()
tsk = str(row[3]).strip()
if f"{proj}||{tsk}" == task_key:
ws.cell(row=idx, column=11).value = new_status
wb.save(EXCEL_PATH)
return True
return False
except Exception as e:
log.error("Ошибка записи в Excel: %s", e)
return False
---------- Форматирование сообщения с задачей ----------
def format_task(t):
return (
f"🔔 <b>Напоминание о задаче!</b>\n\n"
f"📁 Проект: {html.escape(t['project'])}\n"
f"👤 Исполнитель: {html.escape(t['assignee'])}\n"
f"📋 Задача: {html.escape(t['task'])}\n"
f"📅 Срок: {html.escape(t['deadline'])}"
)
---------- Приём файла от вас ----------
async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
if update.effective_user.id != MY_ID:
await update.message.reply_text("⛔ У вас нет прав на загрузку файла.")
return
doc = update.message.document
if not doc or not doc.file_name.endswith(".xlsx"):
    await update.message.reply_text("Пожалуйста, отправьте файл Excel (.xlsx)")
return

await update.message.reply_text("Файл получен, сохраняю...")
file = await context.bot.get_file(doc.file_id)
await file.download_to_drive(EXCEL_PATH)
await update.message.reply_text(
    "✅ Файл обновлён! Теперь напишите /tasks, чтобы разослать задачи."
)
---------- Рассылка задач (только вы) ----------
async def cmd_tasks(update: Update, context: ContextTypes.DEFAULT_TYPE):
if update.effective_user.id != MY_ID:
await update.message.reply_text("⛔ У вас нет прав на рассылку задач.")
return
tasks = read_tasks()
if not tasks:
    await update.message.reply_text("Нет данных. Сначала отправьте файл Excel.")
    return

sent = 0
for task_index, t in enumerate(tasks):
    uid = USERS.get(t["assignee"])
    if not uid:
        continue

    keyboard = [[
        InlineKeyboardButton("✅ Выполнено", callback_data=f"done_{task_index}"),
        InlineKeyboardButton("⏳ Продлить", callback_data=f"extend_{task_index}"),
    ]]
    try:
        await context.bot.send_message(
            chat_id=uid,
            text=format_task(t),
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(keyboard),
        )
        sent += 1
    except Exception as e:
        log.warning("Не отправлено %s: %s", t["assignee"], e)

context.bot_data["tasks"] = tasks
await update.message.reply_text(f"Отправлено задач: {sent}")
---------- Сводка для начальника (группировка по отделам) ----------
async def cmd_all(update: Update, context: ContextTypes.DEFAULT_TYPE):
if update.effective_user.id != MY_ID:
await update.message.reply_text("⛔ У вас нет прав на просмотр сводки.")
return
tasks = read_tasks()
if not tasks:
    await update.message.reply_text("Нет данных. Сначала отправьте файл Excel.")
    return

grouped_by_dept = {}
for t in tasks:
    grouped_by_dept.setdefault(t["department"], []).append(t)

header = f"📋 <b>Сводка по всем задачам</b> (Всего: {len(tasks)} шт.)\n\n"
blocks = []

for dept, dept_tasks in grouped_by_dept.items():
    dept_block = f"🏢 <b>Отдел: {html.escape(dept)}</b> ({len(dept_tasks)} задач)\n"
    dept_block += "➖➖➖➖➖➖➖➖➖➖\n"
    for i, t in enumerate(dept_tasks, 1):
        dept_block += (
            f"{i}. <b>{html.escape(t['project'])}</b>\n"
            f"   👤 {html.escape(t['assignee'])}\n"
            f"   📋 {html.escape(t['task'])}\n"
            f"   📅 Срок: {html.escape(t['deadline'])}\n"
            f"   📊 Статус: {html.escape(t['status'])}\n\n"
        )
    blocks.append(dept_block)

current_message = header
for block in blocks:
    if len(current_message) + len(block) > 4000:
        await context.bot.send_message(
            chat_id=CHIEF_ID, text=current_message, parse_mode="HTML"
        )
        current_message = ""
    current_message += block

if current_message.strip():
    await context.bot.send_message(
        chat_id=CHIEF_ID, text=current_message, parse_mode="HTML"
    )

await update.message.reply_text("✅ Сводка отправлена начальнику (сгруппирована по отделам).")
---------- Обработка нажатий на кнопки ----------
async def button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
query = update.callback_query
await query.answer()
# Кнопка-заглушка после выбора — просто игнорируем
if query.data == "ignore":
    return

try:
    action, task_index_str = query.data.split("_", 1)
    task_index = int(task_index_str)
except (ValueError, AttributeError):
    await query.message.reply_text("⚠️ Некорректная кнопка.")
    return

tasks = context.bot_data.get("tasks", [])
if not tasks or task_index >= len(tasks):
    await query.message.reply_text(
        "⚠️ Ошибка: задача не найдена. Пожалуйста, отправьте файл и сделайте рассылку заново."
    )
    return

current_task = tasks[task_index]

if action == "done":
    new_text = "✅ СУПЕР!"
    action_type = "done"
elif action == "extend":
    new_text = "⏳ Это печально"
    action_type = "extend"
else:
    await query.message.reply_text("⚠️ Неизвестное действие.")
    return

new_keyboard = InlineKeyboardMarkup([[InlineKeyboardButton(new_text, callback_data="ignore")]])
await query.
edit_message_reply_markup(reply_markup=new_keyboard)

context.user_data["pending_action"] = {
    "action": action_type,
    "key": current_task["key"],
    "user": query.from_user.username or query.from_user.first_name,
}

await query.message.reply_text(
    f"Вы выбрали <b>{new_text}</b>.\n"
    f"Пожалуйста, напишите комментарий к этой задаче (одним сообщением):",
    parse_mode="HTML",
)
---------- Обработка текста (комментария) и ОТЧЕТ ----------
async def handle_comment(update: Update, context: ContextTypes.DEFAULT_TYPE):
pending = context.user_data.get("pending_action")
if not pending:
return
comment_text = update.message.text
task_key = pending["key"]
action_type = pending["action"]

if action_type == "done":
    new_status = "Завершено"
    display_status = "✅ Выполнено"
else:
    new_status = "В процессе (Продлено)"
    display_status = "⏳ Продлен срок"

update_excel_status_by_key(task_key, new_status)

tasks = read_tasks()
task_info = next((t for t in tasks if t["key"] == task_key), None)

if task_info:
    real_assignee = task_info["assignee"]
    project_name = task_info["project"]
    task_name = task_info["task"]
else:
    real_assignee = "—"
    project_name = "—"
    task_name = "—"

report = (
    f"🔔 <b>Отчёт по задаче</b>\n\n"
    f"📁 <b>Проект:</b> {html.escape(project_name)}\n"
    f"📋 <b>Задача:</b> {html.escape(task_name)}\n"
    f"👤 <b>Исполнитель:</b> {html.escape(real_assignee)}\n"
    f"📊 <b>Статус:</b> {html.escape(display_status)}\n"
    f"💬 <b>Комментарий:</b> {html.escape(comment_text)}"
)

for admin_id in [MY_ID, CHIEF_ID]:
    try:
        await context.bot.send_message(
            chat_id=admin_id, text=report, parse_mode="HTML"
        )
    except Exception as e:
        log.warning("Не удалось отправить отчёт %s: %s", admin_id, e)

await update.message.reply_text(
    "Спасибо! Ваш комментарий и статус отправлены руководству."
)
context.user_data.pop("pending_action", None)
---------- Служебные команды ----------
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
await update.message.reply_text(
f"Ваш ID: {update.effective_user.id}\n\n"
"Отправьте мне файл Excel (.xlsx), затем напишите /tasks для рассылки."
)
---------- Веб-сервер для Render ----------
class HealthHandler(BaseHTTPRequestHandler):
def do_GET(self):
self.send_response(200)
self.end_headers()
self.wfile.write(b"Bot is alive")
def log_message(self, fmt, *args):
    # Не спамим логами health-check
    pass
def run_health_server():
port = int(os.environ.get("PORT", 10000))
server = HTTPServer(("0.0.0.0", port), HealthHandler)
server.serve_forever()
---------- Запуск ----------
def main():
app = Application.builder().token(TOKEN).build()
app.add_handler(CommandHandler("start", cmd_start))
app.add_handler(CommandHandler("tasks", cmd_tasks))
app.add_handler(CommandHandler("all", cmd_all))
app.add_handler(CallbackQueryHandler(button_handler))
app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_comment))

log.info("Бот запущен и готов к работе")
app.run_polling()
if name == "main":
threading.Thread(target=run_health_server, daemon=True).start()
main()
