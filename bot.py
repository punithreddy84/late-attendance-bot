import os
from datetime import datetime
from openpyxl import load_workbook, Workbook

from telegram import Update
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# ==========================
# SETTINGS
# ==========================

BOT_TOKEN = os.environ["BOT_TOKEN"]

MASTER_FILE = "Roll_No_and_Name.xlsx"
ATTENDANCE_FILE = "Attendance.xlsx"

ROLL = 1


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("📌 Enter your Roll Number:")
    return ROLL


async def save_attendance(update: Update, context: ContextTypes.DEFAULT_TYPE):
    roll = update.message.text.strip().upper()

    # Check student database
    if not os.path.exists(MASTER_FILE):
        await update.message.reply_text("❌ Roll_No_and_Name.xlsx not found.")
        return ConversationHandler.END

    wb = load_workbook(MASTER_FILE)
    ws = wb["Students"]

    student_name = None

    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0]).strip().upper() == roll:
            student_name = row[1]
            break

    if student_name is None:
        await update.message.reply_text("❌ Roll Number not found.")
        return ConversationHandler.END

    # Attendance file
    if os.path.exists(ATTENDANCE_FILE):
        awb = load_workbook(ATTENDANCE_FILE)
        aws = awb.active
    else:
        awb = Workbook()
        aws = awb.active
        aws.title = "Attendance"
        aws.append([
            "Roll Number",
            "Student Name",
            "Date",
            "Time"
        ])

    now = datetime.now()

    aws.append([
        roll,
        student_name,
        now.strftime("%d-%m-%Y"),
        now.strftime("%H:%M:%S")
    ])

    awb.save(ATTENDANCE_FILE)

    await update.message.reply_text(
        f"""✅ Attendance Recorded Successfully

👤 Name: {student_name}
🆔 Roll Number: {roll}
📅 Date: {now.strftime('%d-%m-%Y')}
⏰ Time: {now.strftime('%H:%M:%S')}
"""
    )

    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Cancelled.")
    return ConversationHandler.END


def main():
    app = ApplicationBuilder().token(BOT_TOKEN).build()

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            ROLL: [
                MessageHandler(
                    filters.TEXT & ~filters.COMMAND,
                    save_attendance
                )
            ]
        },
        fallbacks=[
            CommandHandler("cancel", cancel)
        ],
    )

    app.add_handler(conv_handler)

    print("🤖 Bot Started Successfully...")

    app.run_polling()


if __name__ == "__main__":
    main()
