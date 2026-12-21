import os
import re
import sqlite3
from datetime import datetime
from flask import Flask, request, abort, send_file
from linebot import LineBotApi, WebhookHandler
from linebot.exceptions import InvalidSignatureError
from linebot.models import (
    MessageEvent, TextMessage, TextSendMessage,
    PostbackEvent, FlexSendMessage, BubbleContainer, BoxComponent,
    TextComponent, ButtonComponent, PostbackAction, MessageAction
)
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
        unit TEXT DEFAULT '',
        order_date TEXT,
        store_name TEXT DEFAULT '',
        created_at TEXT,
        status TEXT DEFAULT 'open'
    )''')
    for col, typ in [("unit", "TEXT DEFAULT ''"), ("order_date", "TEXT"), ("store_name", "TEXT DEFAULT ''")]:
        try:
            c.execute(f"ALTER TABLE orders ADD COLUMN {col} {typ}")
        except:
            pass
    conn.commit()
    conn.close()

init_db()

def is_admin(user_id):
    return user_id in [uid.strip() for uid in LINE_ADMIN_USER_IDS if uid.strip()]

def extract_date(text):
    patterns = [
        r'(\d{1,2}[/.-]\d{1,2})',
        r'(\d{4}[/.-]\d{1,2}[/.-]\d{1,2})',
        r'(\d{1,2}月\d{1,2}日)',
    ]
    for p in patterns:
        m = re.search(p, text)
        if m:
            return m.group(1)
    return None

def is_date_line(line):
    return extract_date(line) is not None

def parse_orders(text):
    results = []
    lines = [ln.strip() for ln in text.strip().split('\n') if ln.strip()]
    chinese_nums = {"兩": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    units_list = ['斤', '條', '盒', '個', '塊', '件', '片', '包', '支', '箱', '跟', '根', '兩', '袋', '把', '公斤', '板', '版', '罐', '瓶', '份', '捆', '串', '顆', '杯', '碗', '盤', '隻', '尾']
    units_pattern = '|'.join(units_list)
    
    order_date = None
    store_name = ""
    date_line_index = -1
    
    for i, line in enumerate(lines):
        if is_date_line(line):
            order_date = extract_date(line)
            date_line_index = i
            if i + 1 < len(lines):
                next_line = lines[i + 1]
                if not re.search(rf'\d+\s*({units_pattern})', next_line) and not re.search(r'[xX×]\s*\d+', next_line):
                    store_name = next_line
            break
    
    patterns = [
        rf'(.+?)\s*[xX×]\s*(\d+)\s*({units_pattern})?',
        rf'(.+?)\s*(兩|二|三|四|五|六|七|八|九|十)\s*({units_pattern})?',
        rf'(.+?)\s*(\d+)\s*({units_pattern})',
        r'(.+?)\s+(\d+)\s*$',
    ]
    
    start_idx = 0
    if date_line_index >= 0:
        start_idx = date_line_index + 1
        if store_name:
            start_idx = date_line_index + 2
    
    for line in lines[start_idx:]:
        if is_date_line(line):
            continue
        for pattern in patterns:
            match = re.search(pattern, line)
            if match:
                product = match.group(1).strip()
                qty_str = match.group(2)
                unit = match.group(3) if len(match.groups()) >= 3 and match.group(3) else ''
                
                if qty_str in chinese_nums:
                    quantity = chinese_nums[qty_str]
                else:
                    try:
                        quantity = int(qty_str)
                    except:
                        continue
                
                product = re.sub(r'^[\s\-\*\#]+|[\s\-\*\#]+$', '', product)
                if product and quantity > 0 and quantity < 10000:
                    results.append((product, quantity, unit, order_date, store_name))
                    break
    return results

def get_summary_reply(group_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""SELECT product, unit, SUM(quantity), order_date, store_name 
                 FROM orders WHERE group_id=? AND status='open' 
                 GROUP BY product, unit, order_date, store_name""", (group_id,))
    rows = c.fetchall()
    conn.close()
    if not rows:
        return "目前沒有訂單。"
    reply = "【目前訂單彙整】\n"
    for p, u, q, d, s in rows:
        unit_str = u if u else ""
        date_str = f"（{d}）" if d else ""
        store_str = f" [{s}]" if s else ""
        reply += f"{p} {q}{unit_str}{date_str}{store_str}\n"
    return reply.strip()

def create_order_flex():
    return FlexSendMessage(
        alt_text="訂單操作按鈕",
        contents=BubbleContainer(
            body=BoxComponent(
                layout="vertical",
                contents=[
                    TextComponent(text="訂單已收到", weight="bold", size="xl"),
                    TextComponent(text="請選擇操作", margin="md", size="sm", color="#666666"),
                    ButtonComponent(
                        action=PostbackAction(label="確認訂單", data="action=confirm"),
                        style="primary",
                        margin="lg",
                        height="sm"
                    ),
                    ButtonComponent(
                        action=PostbackAction(label="查看彙整", data="action=summary"),
                        style="secondary",
                        margin="md",
                        height="sm"
                    ),
                    ButtonComponent(
                        action=MessageAction(label="幫助", text="幫助"),
                        margin="md",
                        height="sm"
                    )
                ]
            )
        )
    )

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
            "• 格式範例：\n"
            "  12/22 下單\n"
            "  萬隆\n"
            "  高麗菜 30斤\n"
            "• 日期下一行會被當作店家名稱\n"
            "• 可用按鈕操作或輸入指令\n"
            "管理員：關閉訂單 / 重置訂單 / 匯出"
        )
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=help_text))
        return

    if text == "彙整":
        reply = get_summary_reply(group_id)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    if text == "我的訂單":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, quantity, unit, order_date, store_name FROM orders WHERE group_id=? AND user_id=? AND status='open'", (group_id, user_id))
        rows = c.fetchall()
        conn.close()
        if not rows:
            reply = "你目前沒有訂單。"
        else:
            reply = "【你的訂單】\n"
            for p, q, u, d, s in rows:
                unit_str = u if u else ""
                date_str = f"（{d}）" if d else ""
                store_str = f" [{s}]" if s else ""
                reply += f"{p} {q}{unit_str}{date_str}{store_str}\n"
            reply = reply.strip()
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

    if text.strip() == "下單":
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="訂單已成功送出！"))
        return

    orders = parse_orders(text)
    if orders:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        for product, quantity, unit, order_date, store_name in orders:
            c.execute("""INSERT INTO orders 
                         (group_id, user_id, user_name, product, quantity, unit, order_date, store_name, created_at) 
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                      (group_id, user_id, user_name, product, quantity, unit, order_date, store_name, datetime.now().isoformat()))
        conn.commit()
        conn.close()
        
        reply_lines = ["已收到以下訂單："]
        if orders[0][3]:
            reply_lines.append(f"日期：{orders[0][3]}")
        if orders[0][4]:
            reply_lines.append(f"店家：{orders[0][4]}")
        for product, quantity, unit, order_date, store_name in orders:
            unit_str = unit if unit else ""
            reply_lines.append(f"• {product} {quantity}{unit_str}")
        reply = "\n".join(reply_lines)
        
        # 同時回覆文字 + Flex 按鈕
        line_bot_api.reply_message(
            event.reply_token,
            [TextSendMessage(text=reply), create_order_flex()]
        )
    else:
        # 非訂單訊息不回覆（保持沉默）
        return

@handler.add(PostbackEvent)
def handle_postback(event):
    data = event.postback.data
    group_id = getattr(event.source, "group_id", None) or "private"
    
    if data == "action=summary":
        reply = get_summary_reply(group_id)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
    elif data == "action=confirm":
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="訂單已確認！"))

@app.route("/export/<group_id>")
def export_excel(group_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_name, product, quantity, unit, order_date, store_name, created_at FROM orders WHERE group_id=? ORDER BY created_at", (group_id,))
    rows = c.fetchall()
    conn.close()

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "明細"
    ws1.append(["姓名", "產品", "數量", "單位", "訂單日期", "店家", "建立時間"])
    for row in rows:
        ws1.append(row)

    ws2 = wb.create_sheet("彙整")
    conn2 = sqlite3.connect(DB_PATH)
    c2 = conn2.cursor()
    c2.execute("SELECT product, unit, SUM(quantity), order_date, store_name FROM orders WHERE group_id=? GROUP BY product, unit, order_date, store_name", (group_id,))
    summary = c2.fetchall()
    conn2.close()
    ws2.append(["產品", "單位", "總數量", "訂單日期", "店家"])
    for s in summary:
        ws2.append(s)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f"orders_{group_id}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
