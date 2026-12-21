import os
import re
import sqlite3
from datetime import datetime
from flask import Flask, request, abort, send_file
from linebot import LineBotApi, WebhookHandler
from linebot.exceptions import InvalidSignatureError
from linebot.models import MessageEvent, TextMessage, TextSendMessage
from openpyxl import Workbook
from io import BytesIO

app = Flask(__name__)

LINE_CHANNEL_ACCESS_TOKEN = os.environ.get("LINE_CHANNEL_ACCESS_TOKEN")
LINE_CHANNEL_SECRET = os.environ.get("LINE_CHANNEL_SECRET")
LINE_ADMIN_USER_IDS = os.environ.get("LINE_ADMIN_USER_IDS", "").split(",")
BASE_URL = os.environ.get("BASE_URL", "")

line_bot_api = LineBotApi(LINE_CHANNEL_ACCESS_TOKEN)
handler = WebhookHandler(LINE_CHANNEL_SECRET)

DB_PATH = "orders.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        group_id TEXT,
        user_id TEXT,
        user_name TEXT,
        product TEXT,
        quantity INTEGER,
        created_at TEXT,
        status TEXT DEFAULT 'open'
    )''')
    conn.commit()
    conn.close()

init_db()

def is_admin(user_id):
    return user_id in [uid.strip() for uid in LINE_ADMIN_USER_IDS if uid.strip()]

def is_date_line(line):
    date_patterns = [
        r'^\d{1,2}[/.-]\d{1,2}$',
        r'^\d{4}[/.-]\d{1,2}[/.-]\d{1,2}$',
        r'^\d{1,2}月\d{1,2}日$',
    ]
    line = line.strip()
    for p in date_patterns:
        if re.match(p, line):
            return True
    return False

def parse_orders(text):
    results = []
    lines = text.strip().split('\n')
    chinese_nums = {"兩": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    units = r'斤|條|盒|袋|包|罐|瓶|個|份|箱|捆|把|串|片|塊|顆|支|杯|碗|盤|隻|尾'
    patterns = [
        rf'(.+?)\s*[xX×]\s*(\d+)\s*(?:{units})?',
        rf'(.+?)\s*(兩|二|三|四|五|六|七|八|九|十)\s*(?:{units})?',
        rf'(.+?)\s*(\d+)\s*(?:{units})',
        r'(.+?)\s+(\d+)\s*$',
    ]
    for line in lines:
        line = line.strip()
        if not line or is_date_line(line):
            continue
        for pattern in patterns:
            match = re.search(pattern, line)
            if match:
                product = match.group(1).strip()
                qty_str = match.group(2)
                if qty_str in chinese_nums:
                    quantity = chinese_nums[qty_str]
                else:
                    try:
                        quantity = int(qty_str)
                    except:
                        continue
                if product and len(product) >= 1 and quantity > 0 and quantity < 10000:
                    product = re.sub(r'^[\s\-\*\#]+|[\s\-\*\#]+$', '', product)
                    if product:
                        results.append((product, quantity))
                        break
    return results

@app.route("/callback", methods=["POST"])
def callback():
    signature = request.headers["X-Line-Signature"]
    body = request.get_data(as_text=True)
    try:
        handler.handle(body, signature)
    except InvalidSignatureError:
        abort(400)
    return "OK"

@handler.add(MessageEvent, message=TextMessage)
def handle_message(event):
    text = event.message.text.strip()
    user_id = event.source.user_id
    group_id = getattr(event.source, "group_id", None) or "private"
    try:
        profile = line_bot_api.get_profile(user_id)
        user_name = profile.display_name
    except:
        user_name = "未知用戶"

    if text in ["我的ID", "我的id", "my id", "我的 ID"]:
        reply = f"你的 user_id 是：\n{user_id}\n\n請把這串文字貼給管理員設定權限。"
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    if text in ["幫助", "help", "說明", "？", "?"]:
        help_text = (
            "【訂單機器人使用說明】\n"
            "• 直接輸入訂單（支援多行）：\n"
            "  雞排 x2\n"
            "  紅茶 兩份\n"
            "  高麗菜 30斤\n"
            "  米血糕 10條\n"
            "• 彙整：查看目前訂單總數\n"
            "• 我的訂單：查看自己的訂單\n"
            "• 我的ID：取得你的 user_id\n"
            "管理員指令：\n"
            "• 關閉訂單\n"
            "• 重置訂單\n"
            "• 匯出"
        )
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=help_text))
        return

    if text == "彙整":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, SUM(quantity) FROM orders WHERE group_id=? AND status='open' GROUP BY product", (group_id,))
        rows = c.fetchall()
        conn.close()
        if not rows:
            reply = "目前沒有訂單。"
        else:
            reply = "【目前訂單彙整】\n" + "\n".join([f"{p}：{q}" for p, q in rows])
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    if text == "我的訂單":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, quantity FROM orders WHERE group_id=? AND user_id=? AND status='open'", (group_id, user_id))
        rows = c.fetchall()
        conn.close()
        if not rows:
            reply = "你目前沒有訂單。"
        else:
            reply = "【你的訂單】\n" + "\n".join([f"{p} x{q}" for p, q in rows])
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    admin_commands = ["關閉訂單", "重置訂單", "匯出"]
    if text in admin_commands and not is_admin(user_id):
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="只有管理員可以執行此指令。"))
        return

    if text == "關閉訂單" and is_admin(user_id):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("UPDATE orders SET status='closed' WHERE group_id=? AND status='open'", (group_id,))
        conn.commit()
        conn.close()
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已關閉本輪訂單。"))
        return

    if text == "重置訂單" and is_admin(user_id):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("DELETE FROM orders WHERE group_id=?", (group_id,))
        conn.commit()
        conn.close()
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已重置所有訂單。"))
        return

    if text == "匯出" and is_admin(user_id):
        export_url = f"{BASE_URL}/export/{group_id}"
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"請點此下載 Excel：\n{export_url}"))
        return

    orders = parse_orders(text)
    if orders:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        for product, quantity in orders:
            c.execute("INSERT INTO orders (group_id, user_id, user_name, product, quantity, created_at) VALUES (?, ?, ?, ?, ?, ?)",
                      (group_id, user_id, user_name, product, quantity, datetime.now().isoformat()))
        conn.commit()
        conn.close()
        reply_lines = ["已收到以下訂單："]
        for product, quantity in orders:
            reply_lines.append(f"• {product} x{quantity}")
        reply = "\n".join(reply_lines)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
    else:
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="無法辨識訂單格式，請參考「幫助」。"))

@app.route("/export/<group_id>")
def export_excel(group_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_name, product, quantity, created_at FROM orders WHERE group_id=? ORDER BY created_at", (group_id,))
    rows = c.fetchall()
    conn.close()

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "明細"
    ws1.append(["姓名", "產品", "數量", "時間"])
    for row in rows:
        ws1.append(row)

    ws2 = wb.create_sheet("彙整")
    conn2 = sqlite3.connect(DB_PATH)
    c2 = conn2.cursor()
    c2.execute("SELECT product, SUM(quantity) FROM orders WHERE group_id=? GROUP BY product", (group_id,))
    summary = c2.fetchall()
    conn2.close()
    ws2.append(["產品", "總數量"])
    for s in summary:
        ws2.append(s)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f"orders_{group_id}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
