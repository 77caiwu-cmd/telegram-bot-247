import logging
from telegram import Update, ReplyKeyboardMarkup, InputFile
from telegram.ext import (
    ApplicationBuilder,
    MessageHandler,
    CommandHandler,
    ContextTypes,
    filters
)
import asyncio
import sqlite3
from datetime import datetime, timedelta
import pandas as pd
from io import BytesIO

# ===================== CONFIG =====================
BOT_TOKEN = "8305460109:AAGTVPeJxO7BaKOrpvA9gzH8yuYL2u5ZDTI"
ADMIN_ID = 6184538061  # ID admin
GROUP_CHAT_ID = -1003456942043  # ID nhóm nhận tổng hợp

ACTIVITIES = {
    "🍚 吃饭": ("吃饭", 40),
    "🚬 抽烟": ("抽烟", 10),
    "🚻 洗手间": ("洗手间", 15),
    "🛒 超市": ("超市", 10),
    "📦 拿快递": ("拿快递", 15),
}

BACK_BTN = "回座"
active_users = {}
USER_RESPONSES = {}
daily_overtime = {}  # Tổng thời gian quá giờ trong ngày

# ================= DATABASE =====================
conn = sqlite3.connect("activity_logs.db", check_same_thread=False)
cur = conn.cursor()
cur.execute("""
CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT,
    activity TEXT,
    start_time TEXT,
    end_time TEXT,
    used_seconds INTEGER,
    overtime_seconds INTEGER,
    date TEXT
)
""")
conn.commit()

# ================= UTIL ==========================
def today():
    return datetime.now().strftime("%Y-%m-%d")

def fmt_hms(sec):
    h = sec // 3600
    m = (sec % 3600) // 60
    s = sec % 60
    parts = []
    if h > 0:
        parts.append(f"{h:02}小时")
    if m > 0 or h > 0:
        parts.append(f"{m:02}分钟")
    parts.append(f"{s:02}秒")
    return "".join(parts)

def fmt_datetime(dt):
    return dt.strftime("%m/%d    %H : %M:%S")

keyboard = ReplyKeyboardMarkup(
    [
        ["🍚 吃饭", "🚬 抽烟", "🛒 超市"],
        ["🚻 洗手间", "📦 拿快递"],
        [BACK_BTN]
    ],
    resize_keyboard=True,
    one_time_keyboard=False
)

# ================= TIMER =========================
async def run_timer(ctx, uid):
    info = active_users.get(uid)
    if not info:
        return

    total_seconds = info["limit"]
    warn_time = total_seconds - 120

    # Gửi cảnh báo trước 2 phút
    if warn_time > 0:
        await asyncio.sleep(warn_time)
        if uid in active_users:
            await ctx.bot.send_message(
                chat_id=info["chat"],
                text=f"⚠️ {info['user']} {info['act']} 还有2分钟请回座！",
                reply_to_message_id=info["message_id"]
            )

    # Chờ thêm 2 phút cuối -> báo hết giờ
    await asyncio.sleep(120)

    if uid in active_users:
        await ctx.bot.send_message(
            chat_id=info["chat"],
            text="⏰ 时间到了请快点回座哦。。"
        )

# ================= EXPORT ========================
def export_to_excel(date_str=None):
    if date_str is None:
        date_str = today()

    conn2 = sqlite3.connect("activity_logs.db")
    df = pd.read_sql("SELECT * FROM logs WHERE date = ?", conn2, params=(date_str,))
    conn2.close()

    if df.empty:
        return None, None

    df["overtime_minutes"] = (df["overtime_seconds"] / 60).round(1)
    df["used_minutes"] = (df["used_seconds"] / 60).round(1)

    summary = df.groupby(["username", "activity"]).agg(
        total_times=("id", "count"),
        total_used_minutes=("used_seconds", lambda x: round(x.sum()/60,1)),
        total_overtime_minutes=("overtime_seconds", lambda x: round(x.sum()/60,1))
    ).reset_index()

    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name="细节", index=False)
        summary.to_excel(writer, sheet_name="总结", index=False)

    output.seek(0)
    filename = f"overtime_{date_str}.xlsx"
    return output, filename

# ================= HANDLE /EXPORT =================
async def export_command(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id

    if user_id != ADMIN_ID:
        await update.message.reply_text("❌ 权限不足")
        return

    args = ctx.args if hasattr(ctx, "args") else []
    date_str = None

    if args:
        try:
            datetime.strptime(args[0], "%Y-%m-%d")
            date_str = args[0]
        except:
            await update.message.reply_text("日期格式错误，请使用 YYYY-MM-DD 或不填（默认今天）")
            return

    output, filename = export_to_excel(date_str)
    if output is None:
        await ctx.bot.send_message(chat_id=ADMIN_ID, text=f"ℹ️ 在 {date_str or today()} 没有发现记录。")
        return

    # Gửi file cho admin
    await ctx.bot.send_document(chat_id=ADMIN_ID, document=InputFile(output, filename=filename))
    await ctx.bot.send_message(chat_id=ADMIN_ID, text=f"📄 报告 {date_str} 已发 admin!")

    # Gửi cùng file cho nhóm
    output.seek(0)  # reset trước khi gửi lần thứ 2
    await ctx.bot.send_document(chat_id=GROUP_CHAT_ID, document=InputFile(output, filename=filename))
    await ctx.bot.send_message(chat_id=GROUP_CHAT_ID, text=f"📄 打卡迟到报告  {date_str} 已发群!")

# ================= HANDLE MESSAGES =================
async def handle(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    user = update.message.from_user
    uid = user.id
    name = user.full_name
    text = update.message.text

    reply = USER_RESPONSES.get(uid, f"您好 {name}! 您刚打卡: {text}")
    await update.message.reply_text(reply)

    if text == BACK_BTN:
        data = active_users.pop(uid, None)
        if not data:
            await update.message.reply_text("❌ 当前没有进行中的打卡", reply_markup=keyboard)
            return

        now_ts = int(datetime.now().timestamp())
        used = now_ts - data["start"]
        over = max(0, used - data["limit"])

        # Lưu log
        cur.execute("""
            INSERT INTO logs (username, activity, start_time, end_time, used_seconds, overtime_seconds, date)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            name,
            data["act"],
            datetime.fromtimestamp(data["start"]).strftime("%H:%M:%S"),
            datetime.fromtimestamp(now_ts).strftime("%H:%M:%S"),
            used,
            over,
            today()
        ))
        conn.commit()

        # Cập nhật tổng thời gian quá giờ trong ngày
        if over > 0:
            daily_overtime[name] = daily_overtime.get(name, 0) + over
            # Gửi thông báo admin riêng
            await ctx.bot.send_message(
                chat_id=ADMIN_ID,
                text=f"⚠️ {name} 已超时 {data['act']}\n📢总本次超时: {fmt_hms(over)}"
            )

        # Thống kê cho người dùng
        cur.execute("""
            SELECT activity, SUM(used_seconds), COUNT(*) 
            FROM logs 
            WHERE username=? AND date=?
            GROUP BY activity
        """, (name, today()))
        all_logs = cur.fetchall()

        total_time_all = sum(row[1] for row in all_logs)
        act_total_time = next((row[1] for row in all_logs if row[0]==data["act"]), 0)

        reply_text = (
            f"用户：{name}\n"
            f"用户标识：{uid}\n"
            f"✅ {fmt_datetime(datetime.now())} 回座打卡成功：{data['act']}\n"
            f"本次耗时：{fmt_hms(used)}\n"
        )

        if over > 0:
            reply_text += f"⏰ 本次超时：{fmt_hms(over)}\n"
        else:
            reply_text += "✅ 本次未超时\n"

        reply_text += (
            f"今日累计{data['act']}时间：{fmt_hms(act_total_time)}\n"
            f"今日累计活动总时间：{fmt_hms(total_time_all)}\n"
        )

        for row in sorted(all_logs, key=lambda x: x[2], reverse=True):
            reply_text += f"本日{row[0]}：{row[2]}次\n"

        await ctx.bot.send_message(
            chat_id=data["chat"],
            text=reply_text,
            reply_to_message_id=data["message_id"]
        )

        # Gửi tổng hợp nhóm khi có người quá giờ
        if daily_overtime:
            summary_msg = "📢 今日打卡工作总结:\n"
            for u, sec in daily_overtime.items():
                summary_msg += f"{u}: {fmt_hms(sec)}\n"
            await ctx.bot.send_message(chat_id=GROUP_CHAT_ID, text=summary_msg)

        return

    if text not in ACTIVITIES:
        await update.message.reply_text("请选择打卡项目：", reply_markup=keyboard)
        return

    if uid in active_users:
        await update.message.reply_text("❌ 你还没有结束上一个活动", reply_markup=keyboard)
        return

    act, mins = ACTIVITIES[text]
    start_ts = int(datetime.now().timestamp())
    start_str = datetime.fromtimestamp(start_ts).strftime("%H:%M:%S")

    active_users[uid] = {
        "user": name,
        "act": act,
        "start": start_ts,
        "end": start_ts + mins*60,
        "limit": mins*60,
        "chat": update.message.chat_id,
        "message_id": update.message.message_id
    }

    cur.execute("""
        SELECT COUNT(*) FROM logs
        WHERE username=? AND activity=? AND date=?
    """, (name, act, today()))
    today_count = cur.fetchone()[0] + 1

    msg = (
        f"{name}\n"
        f"✅ 打卡成功：{act} · {start_str}\n"
        f"⚠️ 注意：这是您第 {today_count} 次 {act}\n"
        f"本次活动时间限制：{mins} 分钟\n"
        f"提示：活动完成后请及时打卡回座\n"
        f"回座：{BACK_BTN}"
    )
    await update.message.reply_text(msg, reply_markup=keyboard)

    asyncio.create_task(run_timer(ctx, uid))

# ================= DAILY RESET + AUTO EXPORT =================
async def daily_reset(bot):
    while True:
        now = datetime.now()
        next_midnight = now.replace(hour=0, minute=0, second=0, microsecond=0) + timedelta(days=1)
        wait_seconds = (next_midnight - now).total_seconds()
        await asyncio.sleep(wait_seconds)

        yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")

        # Xuất báo cáo file Excel
        output, filename = export_to_excel(yesterday)
        if output:
            try:
                # Gửi admin
                await bot.send_document(chat_id=ADMIN_ID, document=InputFile(output, filename=filename))
                await bot.send_message(chat_id=ADMIN_ID, text=f"📄 打卡迟到 {yesterday} 已发!")

                # Gửi nhóm
                output.seek(0)
                await bot.send_document(chat_id=GROUP_CHAT_ID, document=InputFile(output, filename=filename))
                await bot.send_message(chat_id=GROUP_CHAT_ID, text=f"📄 今日打卡工作总结 {yesterday}")
            except Exception as e:
                await bot.send_message(chat_id=ADMIN_ID, text=f"❌ 报告提交错误: {e}")

        # Reset active_users và daily_overtime
        active_users.clear()
        daily_overtime.clear()
        try:
            await bot.send_message(chat_id=ADMIN_ID, text="🔄 00:00 打卡系统自动重置完成")
        except:
            pass

# ================= START BOT =================
async def post_init(app):
    asyncio.create_task(daily_reset(app.bot))

logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)

print("🤖 Bot 已启动...")

app = ApplicationBuilder().token(BOT_TOKEN).post_init(post_init).build()
app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle))
app.add_handler(CommandHandler("export", export_command))
app.run_polling()