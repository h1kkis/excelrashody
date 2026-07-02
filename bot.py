import logging
import os
import re
from datetime import date, time
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup, Update
from telegram.ext import (
    Application,
    ApplicationHandlerStop,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    TypeHandler,
    filters,
)

from storage import (
    EXCEL_FILE,
    ExcelLockedError,
    delete_last_expense,
    export_month,
    flush_pending,
    format_month,
    get_budget_status,
    get_month_budgets,
    get_month_stats,
    parse_month_text,
    pending_count,
    reset_excel_file,
    save_expense,
    set_category_budget,
)

load_dotenv()

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

CATEGORY, AMOUNT, EXPORT_MONTH = range(3)
RESET_CONFIRM = "reset_confirm"
RESET_CANCEL = "reset_cancel"
CAT_PREFIX = "cat:"

BTN_ADD = "➕ Добавить расход"
BTN_STATS = "📊 Статистика"
BTN_FILE = "📄 Скачать Excel"
BTN_EXPORT = "📅 Экспорт"
BTN_UNDO = "↩ Отменить"
BTN_BUDGET = "💰 Бюджет"
BTN_SYNC = "🔄 Sync"
BTN_RESET = "🗑 Reset"

MENU_BUTTONS = {
    BTN_ADD,
    BTN_STATS,
    BTN_FILE,
    BTN_EXPORT,
    BTN_UNDO,
    BTN_BUDGET,
    BTN_SYNC,
    BTN_RESET,
}

QUICK_EXPENSE_PATTERN = re.compile(
    r"^(?:(?P<category>.+?)\s+(?P<amount>\d+)|(?P<amount_alt>\d+)\s+(?P<category_alt>.+))$"
)


def get_allowed_user_ids():
    raw = os.getenv("ALLOWED_USER_IDS", "")
    return {int(item.strip()) for item in raw.split(",") if item.strip().isdigit()}


def get_quick_categories():
    raw = os.getenv(
        "QUICK_CATEGORIES",
        "Еда,Транспорт,Дом,Развлечения,Здоровье",
    )
    return [item.strip() for item in raw.split(",") if item.strip()]


def is_allowed(user_id):
    return user_id in get_allowed_user_ids()


def is_reminder_enabled():
    return os.getenv("REMINDER_ENABLED", "true").lower() in {"1", "true", "yes", "on"}


def get_timezone():
    return ZoneInfo(os.getenv("TIMEZONE", "Europe/Moscow"))


def get_reminder_time():
    hour = int(os.getenv("REMINDER_HOUR", "21"))
    minute = int(os.getenv("REMINDER_MINUTE", "0"))
    return time(hour=hour, minute=minute, tzinfo=get_timezone())


def main_keyboard():
    return ReplyKeyboardMarkup(
        [
            [BTN_ADD, BTN_STATS],
            [BTN_FILE, BTN_EXPORT],
            [BTN_UNDO, BTN_BUDGET],
            [BTN_SYNC, BTN_RESET],
        ],
        resize_keyboard=True,
    )


def quick_categories_keyboard():
    categories = get_quick_categories()
    rows = []
    row = []

    for category in categories:
        row.append(InlineKeyboardButton(category, callback_data=f"{CAT_PREFIX}{category}"))
        if len(row) == 2:
            rows.append(row)
            row = []

    if row:
        rows.append(row)

    rows.append([InlineKeyboardButton("✏️ Другая категория", callback_data=f"{CAT_PREFIX}__custom__")])
    return InlineKeyboardMarkup(rows)


def reset_confirm_keyboard():
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("✅ Да, удалить всё", callback_data=RESET_CONFIRM),
                InlineKeyboardButton("❌ Отмена", callback_data=RESET_CANCEL),
            ]
        ]
    )


def format_stats_message(stats):
    month_label = format_month(stats["year"], stats["month"])
    lines = [
        f"📊 Статистика за {month_label}",
        f"Всего: {stats['total']:,} ₽".replace(",", " "),
        f"Записей: {stats['count']}",
    ]

    if stats["by_category"]:
        lines.append("\nПо категориям:")
        budgets = get_month_budgets(stats["year"], stats["month"])
        for category, amount in stats["by_category"].items():
            line = f"• {category}: {amount:,} ₽".replace(",", " ")
            limit = budgets.get(category)
            if limit is not None:
                line += f" / {limit:,} ₽".replace(",", " ")
                if amount > limit:
                    line += " ⚠️"
            lines.append(line)

    return "\n".join(lines)


def format_budgets_message(year, month):
    budgets = get_month_budgets(year, month)
    stats = get_month_stats(year, month)
    month_label = format_month(year, month)

    if not budgets:
        return (
            f"💰 Бюджеты за {month_label} не заданы.\n\n"
            "Пример команды:\n"
            "/budget Еда 15000"
        )

    lines = [f"💰 Бюджеты за {month_label}"]
    for category, limit in sorted(budgets.items()):
        spent = stats["by_category"].get(category, 0)
        remaining = limit - spent
        line = (
            f"• {category}: {spent:,} / {limit:,} ₽".replace(",", " ")
            + f" (осталось {remaining:,} ₽)".replace(",", " ")
        )
        if spent > limit:
            line += " ⚠️"
        lines.append(line)

    lines.append("\nЗадать бюджет:\n/budget Категория 15000")
    return "\n".join(lines)


def parse_quick_expense(text):
    match = QUICK_EXPENSE_PATTERN.match(text.strip())
    if not match:
        return None

    if match.group("amount"):
        return match.group("category").strip(), int(match.group("amount"))

    return match.group("category_alt").strip(), int(match.group("amount_alt"))


def budget_warning(category):
    status = get_budget_status(category)
    if status is None:
        return ""

    if status["spent"] > status["limit"]:
        over = status["spent"] - status["limit"]
        return (
            f"\n\n⚠️ Бюджет по «{category}» превышен на "
            f"{over:,} ₽".replace(",", " ")
        )

    remaining = status["remaining"]
    return f"\n\n💰 По «{category}» осталось {remaining:,} ₽".replace(",", " ")


async def save_expense_message(update, category, amount):
    try:
        expense = save_expense(category, amount)
    except ExcelLockedError:
        await update.message.reply_text(
            "Файл Excel открыт на компьютере — запись заблокирована.\n\n"
            f"Расход «{category} — {amount}» сохранён в очередь.\n"
            "Закройте Excel и нажмите «🔄 Sync»",
            reply_markup=main_keyboard(),
        )
        return

    message = (
        "Расход сохранён:\n"
        f"Дата: {expense['date'].strftime('%d.%m.%Y')}\n"
        f"Категория: {expense['category']}\n"
        f"Сумма: {expense['amount']}"
        + budget_warning(expense["category"])
    )
    if pending_count():
        message += f"\n\nВ очереди ещё {pending_count()} расход(ов). Нажмите «🔄 Sync»"

    await update.message.reply_text(message, reply_markup=main_keyboard())


async def quick_add_expense(update: Update, context: ContextTypes.DEFAULT_TYPE):
    parsed = parse_quick_expense(update.message.text)
    if parsed is None:
        return

    category, amount = parsed
    if amount <= 0 or not category:
        return

    await save_expense_message(update, category, amount)


async def deny_access(update: Update):
    if update.callback_query:
        await update.callback_query.answer("Нет доступа", show_alert=True)
        return

    if update.effective_message:
        await update.effective_message.reply_text(
            "У вас нет доступа к этому боту.\n"
            f"Ваш Telegram ID: {update.effective_user.id}"
        )


async def guard_access(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if user is None or not is_allowed(user.id):
        await deny_access(update)
        raise ApplicationHandlerStop


async def send_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not os.path.exists(EXCEL_FILE):
        await update.message.reply_text(
            "Файл Excel пока пуст. Добавьте расход через «➕ Добавить расход»",
            reply_markup=main_keyboard(),
        )
        return

    await update.message.reply_document(
        document=EXCEL_FILE,
        filename=os.path.basename(EXCEL_FILE),
        caption="Текущий файл расходов",
    )


async def sync_pending(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        count = flush_pending()
    except ExcelLockedError:
        await update.message.reply_text(
            "Excel всё ещё открыт.\n"
            f"Закройте файл «{os.path.basename(EXCEL_FILE)}» и снова нажмите «🔄 Sync»",
            reply_markup=main_keyboard(),
        )
        return

    if count:
        await update.message.reply_text(
            f"В Excel записано отложенных расходов: {count}",
            reply_markup=main_keyboard(),
        )
    else:
        await update.message.reply_text(
            "Отложенных расходов нет.",
            reply_markup=main_keyboard(),
        )


async def show_stats(update: Update, context: ContextTypes.DEFAULT_TYPE, year=None, month=None):
    today = date.today()
    year = year or today.year
    month = month or today.month
    message = format_stats_message(get_month_stats(year, month))
    await update.message.reply_text(message, reply_markup=main_keyboard())


async def stats_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if context.args:
        parsed = parse_month_text(context.args[0])
        if not parsed:
            await update.message.reply_text(
                "Формат: /stats 06.2026",
                reply_markup=main_keyboard(),
            )
            return
        year, month = parsed
    else:
        today = date.today()
        year, month = today.year, today.month

    await show_stats(update, context, year, month)


async def undo_last(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        removed = delete_last_expense()
    except ExcelLockedError:
        await update.message.reply_text(
            "Не удалось удалить — Excel открыт на компьютере.",
            reply_markup=main_keyboard(),
        )
        return

    if removed is None:
        await update.message.reply_text(
            "Нет расходов для удаления.",
            reply_markup=main_keyboard(),
        )
        return

    await update.message.reply_text(
        "Последняя трата удалена:\n"
        f"Дата: {removed['date'].strftime('%d.%m.%Y')}\n"
        f"Категория: {removed['category']}\n"
        f"Сумма: {removed['amount']}",
        reply_markup=main_keyboard(),
    )


async def budgets_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    today = date.today()
    await update.message.reply_text(
        format_budgets_message(today.year, today.month),
        reply_markup=main_keyboard(),
    )


async def budget_set_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if len(context.args) < 2:
        await update.message.reply_text(
            "Формат: /budget Категория 15000\n"
            "Пример: /budget Еда 15000",
            reply_markup=main_keyboard(),
        )
        return

    try:
        amount = int(context.args[-1].replace(" ", ""))
        category = " ".join(context.args[:-1]).strip()
        if amount <= 0 or not category:
            raise ValueError
    except ValueError:
        await update.message.reply_text(
            "Не удалось разобрать команду.\nПример: /budget Еда 15000",
            reply_markup=main_keyboard(),
        )
        return

    year, month, category, amount = set_category_budget(category, amount)
    await update.message.reply_text(
        f"Бюджет за {format_month(year, month)}:\n"
        f"{category} — {amount:,} ₽".replace(",", " "),
        reply_markup=main_keyboard(),
    )


async def export_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if context.args:
        parsed = parse_month_text(context.args[0])
        if not parsed:
            await update.message.reply_text(
                "Формат: /export 06.2026",
                reply_markup=main_keyboard(),
            )
            return ConversationHandler.END
        await send_month_export(update, context, parsed[0], parsed[1])
        return ConversationHandler.END

    return await export_start(update, context)


async def export_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Введите месяц для экспорта в формате MM.YYYY\n"
        "Например: 06.2026",
        reply_markup=main_keyboard(),
    )
    return EXPORT_MONTH


async def receive_export_month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text in MENU_BUTTONS:
        await update.message.reply_text(
            "Экспорт отменён.",
            reply_markup=main_keyboard(),
        )
        return ConversationHandler.END

    parsed = parse_month_text(update.message.text)
    if not parsed:
        await update.message.reply_text(
            "Неверный формат. Введите месяц как MM.YYYY\n"
            "Например: 06.2026"
        )
        return EXPORT_MONTH

    await send_month_export(update, context, parsed[0], parsed[1])
    return ConversationHandler.END


async def send_month_export(update: Update, context: ContextTypes.DEFAULT_TYPE, year, month):
    export_path = export_month(year, month)
    if export_path is None:
        await update.message.reply_text(
            f"За {format_month(year, month)} расходов нет.",
            reply_markup=main_keyboard(),
        )
        return

    await update.message.reply_document(
        document=export_path,
        filename=os.path.basename(export_path),
        caption=f"Экспорт за {format_month(year, month)}",
    )


async def ask_reset_confirmation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Удалить все расходы из Excel и очереди?\n"
        "Это действие необратимо.",
        reply_markup=reset_confirm_keyboard(),
    )


async def reset_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.data == RESET_CANCEL:
        await query.edit_message_text("Сброс отменён.")
        return

    try:
        reset_excel_file()
    except ExcelLockedError:
        await query.edit_message_text(
            "Не удалось очистить Excel — файл открыт на компьютере.\n"
            f"Закройте «{os.path.basename(EXCEL_FILE)}» и попробуйте снова."
        )
        return

    await query.edit_message_text("Все расходы удалены.")


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Привет! Я помогаю записывать расходы в Excel.\n\n"
        "Команды:\n"
        "/add — добавить расход\n"
        "/stats — статистика за месяц\n"
        "/undo — удалить последнюю трату\n"
        "/budget Категория 15000 — бюджет\n"
        "/budgets — список бюджетов\n"
        "/export 06.2026 — экспорт за месяц\n"
        "/file — скачать Excel\n"
        "/sync — записать отложенные расходы\n"
        "/reset — удалить все расходы\n"
        "/cancel — отменить ввод\n\n"
        "Быстрый ввод: отправьте «еда 500» или «500 еда».\n\n"
        "В Excel каждый месяц — отдельный лист (07.2026, 08.2026...).\n\n"
        "Важно: закройте файл Excel на компьютере перед добавлением расходов.",
        reply_markup=main_keyboard(),
    )
    return ConversationHandler.END


async def add_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text(
        "Выберите категорию или введите свою:",
        reply_markup=quick_categories_keyboard(),
    )
    return CATEGORY


async def receive_category_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    category = query.data[len(CAT_PREFIX):]

    if category == "__custom__":
        await query.edit_message_text("Введите категорию расхода:")
        return CATEGORY

    context.user_data["category"] = category
    await query.edit_message_text(f"Категория: {category}\n\nВведите сумму расхода (целое число):")
    return AMOUNT


async def receive_category(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()

    if text in MENU_BUTTONS:
        await update.message.reply_text(
            "Добавление отменено.",
            reply_markup=main_keyboard(),
        )
        return ConversationHandler.END

    if not text:
        await update.message.reply_text("Категория не может быть пустой. Введите категорию:")
        return CATEGORY

    context.user_data["category"] = text
    await update.message.reply_text("Введите сумму расхода (целое число):")
    return AMOUNT


async def receive_amount(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text in MENU_BUTTONS:
        await update.message.reply_text(
            "Добавление отменено.",
            reply_markup=main_keyboard(),
        )
        context.user_data.clear()
        return ConversationHandler.END

    text = update.message.text.strip().replace(" ", "").replace(",", "")

    try:
        amount = int(text)
        if amount <= 0:
            raise ValueError
    except ValueError:
        await update.message.reply_text("Введите корректную сумму (целое число больше 0):")
        return AMOUNT

    category = context.user_data["category"]
    await save_expense_message(update, category, amount)
    context.user_data.clear()
    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text("Ввод отменён.", reply_markup=main_keyboard())
    return ConversationHandler.END


async def menu_buttons(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text

    if text == BTN_STATS:
        await show_stats(update, context)
    elif text == BTN_FILE:
        await send_excel(update, context)
    elif text == BTN_UNDO:
        await undo_last(update, context)
    elif text == BTN_BUDGET:
        await budgets_command(update, context)
    elif text == BTN_SYNC:
        await sync_pending(update, context)
    elif text == BTN_RESET:
        await ask_reset_confirmation(update, context)


async def daily_reminder(context: ContextTypes.DEFAULT_TYPE):
    today = date.today()
    stats = get_month_stats(today.year, today.month)
    text = (
        "⏰ Напоминание: не забудьте записать расходы за сегодня.\n"
        "Нажмите «➕ Добавить расход» или /add"
    )
    if stats["count"]:
        text += (
            f"\n\nЗа {format_month(today.year, today.month)} уже записано: "
            f"{stats['total']:,} ₽".replace(",", " ")
        )

    for user_id in get_allowed_user_ids():
        try:
            await context.bot.send_message(chat_id=user_id, text=text)
        except Exception:
            logger.exception("Не удалось отправить напоминание пользователю %s", user_id)


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logger.exception("Ошибка при обработке обновления", exc_info=context.error)

    if isinstance(update, Update) and update.effective_message:
        await update.effective_message.reply_text(
            "Произошла ошибка. Попробуйте ещё раз.",
            reply_markup=main_keyboard(),
        )


def main():
    token = os.getenv("TELEGRAM_BOT_TOKEN")
    if not token:
        raise SystemExit("Укажите TELEGRAM_BOT_TOKEN в файле .env")

    if not get_allowed_user_ids():
        raise SystemExit("Укажите ALLOWED_USER_IDS в файле .env (ваш Telegram ID)")

    app = Application.builder().token(token).build()

    app.add_handler(TypeHandler(Update, guard_access), group=-1)

    add_conversation = ConversationHandler(
        entry_points=[
            CommandHandler("add", add_start),
            MessageHandler(filters.Regex(f"^{BTN_ADD}$"), add_start),
        ],
        states={
            CATEGORY: [
                CallbackQueryHandler(receive_category_callback, pattern=f"^{CAT_PREFIX}"),
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_category),
            ],
            AMOUNT: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_amount)],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    export_conversation = ConversationHandler(
        entry_points=[
            CommandHandler("export", export_command),
            MessageHandler(filters.Regex(f"^{BTN_EXPORT}$"), export_start),
        ],
        states={
            EXPORT_MONTH: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_export_month),
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("file", send_excel))
    app.add_handler(CommandHandler("sync", sync_pending))
    app.add_handler(CommandHandler("stats", stats_command))
    app.add_handler(CommandHandler("undo", undo_last))
    app.add_handler(CommandHandler("budgets", budgets_command))
    app.add_handler(CommandHandler("budget", budget_set_command))
    app.add_handler(CommandHandler("reset", ask_reset_confirmation))
    app.add_handler(CallbackQueryHandler(reset_callback, pattern=f"^({RESET_CONFIRM}|{RESET_CANCEL})$"))
    app.add_handler(
        MessageHandler(
            filters.Regex(
                f"^({BTN_STATS}|{BTN_FILE}|{BTN_UNDO}|"
                f"{BTN_BUDGET}|{BTN_SYNC}|{BTN_RESET})$"
            ),
            menu_buttons,
        )
    )
    app.add_handler(add_conversation)
    app.add_handler(export_conversation)
    app.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND & filters.Regex(QUICK_EXPENSE_PATTERN),
            quick_add_expense,
        )
    )
    app.add_error_handler(error_handler)

    if is_reminder_enabled() and app.job_queue is not None:
        app.job_queue.run_daily(daily_reminder, time=get_reminder_time())
        logger.info(
            "Напоминание включено на %s (%s)",
            get_reminder_time(),
            get_timezone(),
        )
    elif is_reminder_enabled():
        logger.warning("JobQueue недоступен — напоминания отключены")

    logger.info("Бот запущен. Ожидаю сообщения...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
