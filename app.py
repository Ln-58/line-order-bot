import os
import threading
import re
import json
import sqlite3
from datetime import datetime
from flask import Flask, request, abort, send_file
from linebot import LineBotApi, WebhookHandler
from linebot.exceptions import InvalidSignatureError
from linebot.models import MessageEvent, TextMessage, TextSendMessage
from openpyxl import Workbook
from io import BytesIO
import gspread
from google.oauth2.service_account import Credentials

app = Flask(__name__)

LINE_CHANNEL_ACCESS_TOKEN = os.environ.get("LINE_CHANNEL_ACCESS_TOKEN")
LINE_CHANNEL_SECRET = os.environ.get("LINE_CHANNEL_SECRET")
LINE_ADMIN_USER_IDS = os.environ.get("LINE_ADMIN_USER_IDS", "").split(",")
BASE_URL = os.environ.get("BASE_URL", "")
SUMMARY_GROUP_ID = os.environ.get("SUMMARY_GROUP_ID", "")
GOOGLE_SHEET_ID = os.environ.get("GOOGLE_SHEET_ID", "")
GOOGLE_SHEETS_CREDENTIALS = os.environ.get("GOOGLE_SHEETS_CREDENTIALS", "")

line_bot_api = LineBotApi(LINE_CHANNEL_ACCESS_TOKEN)
handler = WebhookHandler(LINE_CHANNEL_SECRET)

DB_PATH = "orders.db"

def get_gspread_client():
    if not GOOGLE_SHEETS_CREDENTIALS or not GOOGLE_SHEET_ID:
        return None
    try:
        creds_dict = json.loads(GOOGLE_SHEETS_CREDENTIALS)
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        return gspread.authorize(creds)
    except Exception as e:
        print(f"Google Sheets auth failed: {e}")
        return None

def append_to_sheet(row_data):
    client = get_gspread_client()
    if not client:
        return
    try:
        sheet = client.open_by_key(GOOGLE_SHEET_ID).sheet1
        sheet.append_row(row_data)
    except Exception as e:
        print(f"Append to sheet failed: {e}")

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
        order_time TEXT DEFAULT '',
        created_at TEXT,
        status TEXT DEFAULT 'open'
    )''')
    for col, typ in [("unit", "TEXT DEFAULT ''"), ("order_date", "TEXT"), ("store_name", "TEXT DEFAULT ''"), ("order_time", "TEXT DEFAULT ''")]:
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
        rf'(.+?)\s*(\d+\.\d+)\s*({units_pattern})',
        rf'(.+?)\s*(半件|半斤)',
        rf'(.+?)\s*[xX×]\s*(\d+)\s*({units_pattern})?',
        rf'(.+?)\s*(一|兩|二|三|四|五|六|七|八|九|十)\s*({units_pattern})?',
        rf'(.+?)\s*(\d+\.?\d*)\s*({units_pattern})',
        r'(.+?)\s+(\d+\.?\d*)\s*$',
    ]

def extract_time(text):
    m = re.search(r'(早上|上午|中午|下午|晚上)?\s*(\d{1,2})[：:]\s*(\d{1,2})', text)
    return m.group(0).strip() if m else None

def is_date_line(line):
    return extract_date(line) is not None

def is_time_line(line):
    return extract_time(line) is not None

def parse_orders(text):
    results = []
    lines = [ln.strip() for ln in text.strip().split('\n') if ln.strip()]
    chinese_nums = {"一": 1, "兩": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    units_list = ['粒', '半件', '半斤', '斤', '條', '盒', '個', '塊', '件', '片', '包', '支', '箱', '跟', '根', '兩', '袋', '把', '公斤', '板', '版', '罐', '瓶', '份', '捆', '串', '顆', '杯', '碗', '盤', '隻', '尾']
    units_pattern = '|'.join(units_list)
    
    order_date = None
    store_name = ""
    order_time = ""
    date_line_index = -1
    
    for i, line in enumerate(lines):
        if is_date_line(line):
            order_date = extract_date(line)
            date_line_index = i
            if i + 1 < len(lines) and not is_time_line(lines[i+1]) and not re.search(rf'\d+\s*({units_pattern})', lines[i+1]):
                store_name = re.sub(r'^店家[:：]\s*', '', lines[i+1]).strip()
                if i + 2 < len(lines) and is_time_line(lines[i+2]):
                    order_time = extract_time(lines[i+2])
            break
    
    patterns = [
        rf'(.+?)\s*(半件|半斤)',
        rf'(.+?)\s*[xX×]\s*(\d+)\s*({units_pattern})?',
        rf'(.+?)\s*(一|兩|二|三|四|五|六|七|八|九|十)\s*({units_pattern})?',
        rf'(.+?)\s*(\d+\.?\d*)\s*({units_pattern})',
        r'(.+?)\s+(\d+\.?\d*)\s*$',
    ]
    
    start_idx = date_line_index + 1 if date_line_index >= 0 else 0
    if store_name: start_idx += 1
    if order_time: start_idx += 1
    
    for line in lines[start_idx:]:
        if is_date_line(line) or is_time_line(line):
            continue
        for pattern in patterns:
            match = re.search(pattern, line)
            if match:
                product = match.group(1).strip()
                qty_str = match.group(2)
                unit = match.group(3) if len(match.groups()) >= 3 and match.group(3) else ''
                if qty_str in ("半件", "半斤"):
                    quantity = 0.5
                    unit = qty_str
                else:
                    quantity = chinese_nums.get(qty_str, None)
                    if quantity is None:
                        try:
                            quantity = float(qty_str)
                            if quantity == int(quantity):
                                quantity = int(quantity)
                        except:
                            continue
                # 如果有 * ，直接用整行原樣當產品名稱
                if '*' in line or '×' in line:
                    product = line.strip()
                    quantity = 1
                    unit = ""
                else:
                    product = re.sub(r'^[\s\-\*\#（）\(\)]+|[\s\-\*\#（）\(\)]+$', '', product)
                # 必須有單位，或是明確的「產品 數字」格式才算訂單
                if product and 0 < quantity < 10000 and (unit or re.search(r'\d+', line) or '*' in line):
                    # 排除太短或明顯不是產品的內容
                    if len(product) >= 2 and not re.search(r'(意思|但是|明天|優化|哈哈|好的|對啊)', product):
                        results.append((product, quantity, unit, order_date, store_name, order_time))
                        break
        # 如果沒有匹配到任何 pattern，但有 * ，仍然保留整行
        else:
            if '*' in line or '×' in line:
                product = line.strip()
                if len(product) >= 2:
                    results.append((product, 1, "", order_date, store_name, order_time))
    return results


group_timers = {}
AUTO_SUMMARY_ENABLED = True  # 手動開關

def schedule_summary(group_id):
    def send():
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, unit, SUM(quantity), order_date, store_name FROM orders WHERE group_id=? AND status='open' GROUP BY product, unit, order_date, store_name", (group_id,))
        rows = c.fetchall()
        conn.close()
        if rows and SUMMARY_GROUP_ID:
            reply = f"【自動彙整】群組：{group_id}\n"
            reply += "\n".join([f"{p} {q}{u or ''}（{d or ''}）[{s or ''}]" for p,u,q,d,s in rows])
            try:
                line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=reply))
            except Exception as e:
                print(f"Auto summary failed: {e}")
    
    # 取消舊的計時器
    if group_id in group_timers:
        group_timers[group_id].cancel()
    # 設定 5 分鐘後執行
    timer = threading.Timer(300, send)
    timer.start()
    group_timers[group_id] = timer

def forward_to_admins(reply_text):
    admin_ids = [uid.strip() for uid in LINE_ADMIN_USER_IDS if uid.strip()]
    for uid in admin_ids:
        try:
            line_bot_api.push_message(uid, TextSendMessage(text=reply_text))
        except Exception as e:
            print(f"Push to {uid} failed: {e}")
    if SUMMARY_GROUP_ID:
        try:
            line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=reply_text))
        except Exception as e:
            print(f"Forward to group failed: {e}")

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
    global AUTO_SUMMARY_ENABLED
    text = event.message.text.strip()
    user_id = event.source.user_id
    group_id = getattr(event.source, "group_id", None) or "private"
    
    try:
        profile = line_bot_api.get_profile(user_id)
        user_name = profile.display_name
    except:
        user_name = "未知用戶"

    if text in ["我的ID", "我的id"]:
        group_id_msg = f"\n\n本群組 ID：\n{group_id}" if group_id else ""
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"你的 user_id：\n{user_id}{group_id_msg}"))
        return

    # 彙整開關
    if text in ["關閉彙整", "停止彙整"]:
        AUTO_SUMMARY_ENABLED = False
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已關閉自動彙整。之後需要時請輸入「彙整」。"))
        return
    if text in ["開啟彙整", "開始彙整"]:
        AUTO_SUMMARY_ENABLED = True
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已開啟自動彙整。"))
        return
    if text == "彙整":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, quantity, unit FROM orders WHERE group_id=? AND status='open'", (group_id,))
        rows = c.fetchall()
        conn.close()
        if not rows:
            line_bot_api.reply_message(event.reply_token, TextSendMessage(text="目前沒有訂單。"))
            return
        lines_sum = ["目前訂單彙整："]
        for p, q, u in rows:
            lines_sum.append(f"• {p} {q}{u or ''}")
        summary = "\n".join(lines_sum)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=summary))
        try:
            if SUMMARY_GROUP_ID:
                line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=summary))
        except Exception as e:
            print("Manual summary push failed:", e)
        return

    if text in ["幫助", "help", "說明"]:
        help_text = "【使用說明】\n直接輸入訂單即可"
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=help_text))
        return

    if text == "彙整":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT product, unit, SUM(quantity), order_date, store_name FROM orders WHERE group_id=? AND status='open' GROUP BY product, unit, order_date, store_name", (group_id,))
        rows = c.fetchall()
        conn.close()
        reply = "目前沒有訂單。" if not rows else "【目前訂單彙整】\n" + "\n".join([f"{p} {q}{u or ''}（{d or ''}）[{s or ''}]" for p,u,q,d,s in rows])
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        return

    if text == "匯出全部" and is_admin(user_id):
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"全部訂單下載：\n{BASE_URL}/export/all"))
        return

    if text == "匯出" and is_admin(user_id):
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"本群組訂單：\n{BASE_URL}/export/{group_id}"))
        return

    admin_commands = ["關閉訂單", "重置訂單"]
    if text in admin_commands and not is_admin(user_id):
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

    # 處理「追加」
    is_append = "追加" in text
    orders = parse_orders(text.replace("追加", "").strip())
    
    # 必須同時有日期和店家才成立訂單（追加時可從歷史找）
    if is_append and not (orders and orders[0][3] and orders[0][4]):
        # 嘗試從最近訂單取得店家與日期
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT order_date, store_name FROM orders WHERE group_id=? AND status='open' ORDER BY created_at DESC LIMIT 1", (group_id,))
        row = c.fetchone()
        conn.close()
        if row and orders:
            for i in range(len(orders)):
                orders[i] = orders[i][:3] + (row[0], row[1], orders[i][5] if len(orders[i])>5 else "")
    
    if orders and orders[0][3] and orders[0][4]:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        now = datetime.now().isoformat()
        # 非追加時才覆蓋
        if not is_append and orders[0][3] and orders[0][4]:
            c.execute("DELETE FROM orders WHERE group_id=? AND order_date=? AND store_name=? AND status='open'", 
                      (group_id, orders[0][3], orders[0][4]))
        for product, quantity, unit, order_date, store_name, order_time in orders:
            c.execute("""INSERT INTO orders 
                         (group_id, user_id, user_name, product, quantity, unit, order_date, store_name, order_time, created_at) 
                         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                      (group_id, user_id, user_name, product, quantity, unit, order_date, store_name, order_time, now))
            # 寫入 Google Sheets
            append_to_sheet([
                now, group_id, user_name, product, quantity, unit or "", 
                order_date or "", store_name or "", order_time or ""
            ])
        conn.commit()
        conn.close()
        
        reply_lines = ["已收到以下訂單："]
        if orders[0][3]: reply_lines.append(f"日期：{orders[0][3]}")
        if orders[0][4]: reply_lines.append(f"店家：{orders[0][4]}")
        if orders[0][5]: reply_lines.append(f"時間：{orders[0][5]}")
        for product, quantity, unit, _, _, _ in orders:
            if unit == "半斤" and quantity == 0.5:
                reply_lines.append(f"• {product} 半斤")
            elif unit == "" and quantity == 1 and ("*" in product or "×" in product):
                reply_lines.append(f"• {product}")
            else:
                reply_lines.append(f"• {product} {quantity}{unit or ''}")
        reply = "\n".join(reply_lines)
        
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))
        if AUTO_SUMMARY_ENABLED:
            forward_to_admins(f"【新訂單】\n群組：{group_id}\n{reply}")
    else:
        return

@app.route("/export/all")
def export_all():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT group_id, user_name, product, quantity, unit, order_date, store_name, order_time, created_at FROM orders ORDER BY created_at")
    rows = c.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "全部訂單"
    ws.append(["群組ID", "姓名", "產品", "數量", "單位", "日期", "店家", "時間", "建立時間"])
    for row in rows:
        ws.append(row)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name="all_orders.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/export/<group_id>")
def export_excel(group_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_name, product, quantity, unit, order_date, store_name, order_time, created_at FROM orders WHERE group_id=? ORDER BY created_at", (group_id,))
    rows = c.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "訂單"
    ws.append(["姓名", "產品", "數量", "單位", "日期", "店家", "時間", "建立時間"])
    for row in rows:
        ws.append(row)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f"orders_{group_id}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/remind", methods=["GET", "POST"])
def send_reminder():
    reminder_text = "大家晚安，提醒現在是晚上11點還沒叫貨的人，記得叫貨唷"
    # 推送到 SUMMARY_GROUP_ID（可改成多個群組）
    if SUMMARY_GROUP_ID:
        try:
            line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=reminder_text))
            return "Reminder sent", 200
        except Exception as e:
            return f"Failed: {e}", 500
    return "No group configured", 400

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
