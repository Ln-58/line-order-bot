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
    # 建立新表（含 unit 與 order_date）
    c.execute('''CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        group_id TEXT,
        user_id TEXT,
        user_name TEXT,
        product TEXT,
        quantity INTEGER,
        unit TEXT DEFAULT '',
        order_date TEXT,
        created_at TEXT,
        status TEXT DEFAULT 'open'
    )''')
    # 嘗試加入 unit 欄位（如果舊表沒有）
    try:
        c.execute("ALTER TABLE orders ADD COLUMN unit TEXT DEFAULT ''")
    except:
        pass
    try:
        c.execute("ALTER TABLE orders ADD COLUMN order_date TEXT")
    except:
        pass
    conn.commit()
    conn.close()

init_db()

def is_admin(user_id):
    return user_id in [uid.strip() for uid in LINE_ADMIN_USER_IDS if uid.strip()]

def extract_date(text):
    """從文字中找出日期，例如 12/22、2026/12/22"""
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

def parse_orders(text):
    """
    解析多行訂單，回傳 (product, quantity, unit, order_date)
    """
    results = []
    lines = text.strip().split('\n')
    chinese_nums = {"兩": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    units_list = ['斤', '條', '盒', '個', '塊', '件', '片', '包', '支', '箱', '跟', '根', '兩', '袋', '罐', '瓶', '份', '捆', '把', '串', '顆', '杯', '碗', '盤', '隻', '尾']
    units_pattern = '|'.join(units_list)
    
    # 先找日期
    order_date = extract_date(text)
    
    patterns = [
        # 產品 x數字單位 或 產品 ×數字單位
        rf'(.+?)\s*[xX×]\s*(\d+)\s*({units_pattern})?',
        # 產品 中文數字 單位
        rf'(.+?)\s*(兩|二|三|四|五|六|七|八|九|十)\s*({units_pattern})?',
        # 產品 數字單位
        rf'(.+?)\s*(\d+)\s*({units_pattern})',
        # 產品 數字（無單位）
        r'(.+?)\s+(\d+)\s*$',
    ]
    
    for line in lines:
        line = line.strip()
        if not line or extract_date(line):  # 跳過日期行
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
                    results.append((product, quantity, unit, order_date))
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
            "• 直接輸入訂單（支援多行與單位）：\n"
            "  12/22\n"
            "  高麗菜 30斤\n"
            "  米血糕 10條\n"
            "• 最後傳「下單」確認\n"
            "• 彙整：查看目前訂單總數（含單位）\n"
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
        c.execute("""SELECT product, unit, SUM(quantity), order_date 
                     FROM orders WHERE group_id=? AND status='open' 
                     GROUP BY product, unit, order_date""", (group_id,))
        rows = c.fetchall()
        conn.close()
        if not rows:
            reply = "目前沒有訂單。"
        else:
            reply = "【目前訂單彙整】\n"
            for p, u, q, d in rows:
                unit_str = u if u else ""
                date_str = f"（{d}）" if d else ""
                reply += f"{p} {q}{unit_str}{date_str}\n"
            reply = reply.strip()
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    if text == "我的訂單":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, quantity, unit, order_date FROM orders WHERE group_id=? AND user_id=? AND status='open'", (group_id, user_id))
        rows = c.fetchall()
        conn.close()
        if not rows:
            reply = "你目前沒有訂單。"
        else:
            reply = "【你的訂單】\n"
            for p, q, u, d in rows:
                unit_str = u if u else ""
                date_str = f"（{d}）" if d else ""
                reply += f"{p} {q}{unit_str}{date_str}\n"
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

    # 處理「下單」關鍵字
    if text.strip() == "下單":
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="訂單已成功送出！"))
        return

    # 解析並儲存訂單
    orders = parse_orders(text)
    if orders:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        for product, quantity, unit, order_date in orders:
            c.execute("""INSERT INTO orders 
                         (group_id, user_id, user_name, product, quantity, unit, order_date, created_at) 
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                      (group_id, user_id, user_name, product, quantity, unit, order_date, datetime.now().isoformat()))
        conn.commit()
        conn.close()
        
        reply_lines = ["已收到以下訂單："]
        if orders and orders[0][3]:
            reply_lines.append(f"日期：{orders[0][3]}")
        for product, quantity, unit, order_date in orders:
            unit_str = unit if unit else ""
            date_str = ""
            reply_lines.append(f"• {product} {quantity}{unit_str}{date_str}")
        reply = "\n".join(reply_lines)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
    else:
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="無法辨識訂單格式，請參考「幫助」。"))

@app.route("/export/<group_id>")
def export_excel(group_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_name, product, quantity, unit, order_date, created_at FROM orders WHERE group_id=? ORDER BY created_at", (group_id,))
    rows = c.fetchall()
    conn.close()

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "明細"
    ws1.append(["姓名", "產品", "數量", "單位", "訂單日期", "建立時間"])
    for row in rows:
        ws1.append(row)

    ws2 = wb.create_sheet("彙整")
    conn2 = sqlite3.connect(DB_PATH)
    c2 = conn2.cursor()
    c2.execute("SELECT product, unit, SUM(quantity), order_date FROM orders WHERE group_id=? GROUP BY product, unit, order_date", (group_id,))
    summary = c2.fetchall()
    conn2.close()
    ws2.append(["產品", "單位", "總數量", "訂單日期"])
    for s in summary:
        ws2.append(s)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f"orders_{group_id}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
