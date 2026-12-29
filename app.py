import os
import re
import sqlite3
from datetime import datetime
from flask import Flask, request, abort, send_file
from linebot import LineBotApi, WebhookHandler
from linebot.exceptions import InvalidSignatureError
from linebot.models import MessageEvent, TextMessage, TextSendMessage
from io import BytesIO
import openpyxl

app = Flask(__name__)

line_bot_api = LineBotApi(os.environ.get('LINE_CHANNEL_ACCESS_TOKEN'))
handler = WebhookHandler(os.environ.get('LINE_CHANNEL_SECRET'))

DB_PATH = '/tmp/orders.db'
SUMMARY_GROUP_ID = os.environ.get('SUMMARY_GROUP_ID', '')

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS orders
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  group_id TEXT, user_id TEXT, user_name TEXT,
                  product TEXT, quantity REAL, unit TEXT,
                  order_date TEXT, store_name TEXT, order_time TEXT,
                  status TEXT DEFAULT 'open', created_at TEXT, order_no TEXT)''')
    conn.commit()
    conn.close()

init_db()

def get_auto_summary():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT value FROM settings WHERE key='auto_summary'")
    row = c.fetchone()
    conn.close()
    return row[0] == '1' if row else False

def set_auto_summary(enabled):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('auto_summary', ?)", ('1' if enabled else '0',))
    conn.commit()
    conn.close()

def extract_date(text):
    m = re.search(r'(\d{1,2})/(\d{1,2})', text)
    return f"{int(m.group(1))}/{int(m.group(2))}" if m else None

def parse_orders(text):
    lines = [l.strip() for l in text.split('\n') if l.strip()]
    if not lines:
        return []
    order_date = None
    store_name = None
    def looks_like_product(line):
        units_list = ['粒','半件','半斤','斤','條','盒','個','塊','件','片','包','支','箱','跟','根','兩','袋','把','公斤','板','版','顆']
        units_pattern = '|'.join(units_list)
        return bool(re.search(rf'\d+\.?\d*\s*({units_pattern})|半件|半斤', line))

    for i, line in enumerate(lines):
        d = extract_date(line)
        if d and not order_date:
            order_date = d
            if i + 1 < len(lines):
                next_line = lines[i + 1]
                if not looks_like_product(next_line):
                    store_name = next_line
            break
    if not order_date or not store_name or looks_like_product(store_name):
        return []
    units_list = ['粒','半件','半斤','斤','條','盒','個','塊','件','片','包','支','箱','跟','根','兩','袋','把','公斤','板','版','顆']
    units_pattern = '|'.join(units_list)
    patterns = [
        rf'(.+?)\s*(\d+\.?\d*)\s*(兩)',
        rf'(.+?)\s*(\d+\.\d+)\s*({units_pattern})',
        rf'(.+?)\s*(半件|半斤)',
        rf'(.+?)\s*[xX×]\s*(\d+)\s*({units_pattern})?',
        rf'(.+?)\s*(一|二|三|四|五|六|七|八|九|十)\s*({units_pattern})?',
        rf'(.+?)\s*(\d+\.?\d*)\s*({units_pattern})',
        r'(.+?)\s+(\d+\.?\d*)\s*$',
    ]
    # 先把全形括號暫時換成特殊標記，避免被截斷
    def protect_parens(s):
        return s.replace('（', '【').replace('）', '】')
    def restore_parens(s):
        return s.replace('【', '（').replace('】', '）')
    chinese_nums = {'一':1,'兩':2,'二':2,'三':3,'四':4,'五':5,'六':6,'七':7,'八':8,'九':9,'十':10}
    results = []
    for line in lines:
        if line == order_date or line == store_name:
            continue
        if '*' in line or '×' in line:
            results.append((line, 1, "", order_date, store_name, None))
            continue
        # 先處理半斤 / 半件
        if re.search(r'半斤|半件', line):
            m_half = re.search(r'^(.+?)\s*(半斤|半件)\s*(.*)$', line)
            if m_half:
                product = m_half.group(1).strip()
                unit = m_half.group(2)
                note = m_half.group(3).strip()
                if note:
                    product = f"{product} {note}"
                results.append((product, 0.5, unit, order_date, store_name, None))
                continue
        # 允許單位後面有括號說明
        m = re.search(rf'^(.+?)\s*(\d+\.?\d*)\s*({units_pattern})\s*(.*)$', line)
        if not m:
            m = re.search(r'^(.+?)\s*(\d+\.?\d*)\s*(.*)$', line)
        if m:
            product = m.group(1).strip()
            qty_str = m.group(2)
            unit = m.group(3) if len(m.groups()) >= 3 and m.group(3) else ''
            note = m.group(4).strip() if len(m.groups()) >= 4 and m.group(4) else ''
            if note:
                product = f"{product} {note}"
            try:
                quantity = float(qty_str)
                if quantity == int(quantity):
                    quantity = int(quantity)
            except:
                continue
            if product and 0 < quantity < 10000:
                results.append((product, quantity, unit, order_date, store_name, None))
    return results

@app.route("/callback", methods=['POST'])
def callback():
    signature = request.headers['X-Line-Signature']
    body = request.get_data(as_text=True)
    try:
        handler.handle(body, signature)
    except InvalidSignatureError:
        abort(400)
    return 'OK'

@handler.add(MessageEvent, message=TextMessage)
def handle_message(event):
    text = event.message.text.strip()
    group_id = getattr(event.source, 'group_id', None)
    user_id = event.source.user_id

    if text == "我的ID":
        gid = group_id or "（非群組）"
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"你的ID：{user_id}\n群組ID：{gid}"))
        return

    if text in ["匯出全部", "匯出Excel", "匯出"]:
        base_url = request.url_root.rstrip('/')
        export_url = f"{base_url}/export/all"
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=f"請點擊以下網址下載所有訂單 Excel：\n{export_url}"))
        return

    if text in ["重置訂單", "清空訂單"]:
        if not group_id:
            return
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("DELETE FROM orders WHERE group_id=?", (group_id,))
        conn.commit()
        conn.close()
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已重置本群組所有訂單。"))
        return

    if text in ["說明", "幫助", "help"]:
        help_text = """【指令列表】
關閉彙整 / 停止彙整：停止自動轉發
開啟彙整 / 開始彙整：恢復自動轉發
彙整：手動彙整目前訂單
重置訂單：清空本群組訂單
我的ID：顯示你的ID與群組ID
匯出全部：下載所有訂單Excel（網址）"""
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=help_text))
        return

    if text in ["關閉彙整", "停止彙整"]:
        set_auto_summary(False)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已關閉自動彙整。之後需要時請輸入「彙整」。"))
        return
    if text in ["開啟彙整", "開始彙整"]:
        set_auto_summary(True)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text="已開啟自動彙整。"))
        return
    if text == "彙整":
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        # 如果是在指定群組輸入，就彙整所有群組的訂單
        if SUMMARY_GROUP_ID and group_id == SUMMARY_GROUP_ID:
            c.execute("SELECT order_no, order_date, store_name, product, quantity, unit, group_id FROM orders WHERE status='open' ORDER BY order_date, store_name, order_no")
            rows = c.fetchall()
            title = "【全部訂單彙整】"
        else:
            if not group_id:
                conn.close()
                return
            c.execute("SELECT order_no, order_date, store_name, product, quantity, unit, group_id FROM orders WHERE group_id=? AND status='open' ORDER BY order_no", (group_id,))
            rows = c.fetchall()
            title = "目前訂單彙整："
        conn.close()
        if not rows:
            line_bot_api.reply_message(event.reply_token, TextSendMessage(text="目前沒有訂單。"))
            return
        lines = [title]
        current_key = None
        for order_no, order_date, store_name, product, quantity, unit, gid in rows:
            key = (order_date, store_name, order_no)
            if key != current_key:
                if current_key is not None:
                    lines.append("")
                lines.append(f"{order_no or ''} 日期：{order_date} 店家：{store_name}")
                current_key = key
            lines.append(f"• {product} {quantity}{unit or ''}")
        summary = "\n".join(lines)
        line_bot_api.reply_message(event.reply_token, TextSendMessage(text=summary))
        # 如果不是在指定群組輸入，也推送到指定群組
        if SUMMARY_GROUP_ID and group_id != SUMMARY_GROUP_ID:
            try:
                line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=summary))
            except:
                pass
        return

    if not group_id:
        return

    orders = parse_orders(text)
    if not orders:
        return

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    # 同一店家同一天沿用舊號碼
    c.execute("SELECT order_no FROM orders WHERE group_id=? AND order_date=? AND store_name=? AND status='open' LIMIT 1",
              (group_id, orders[0][3], orders[0][4]))
    existing = c.fetchone()
    if existing and existing[0]:
        order_no = existing[0]
    else:
        c.execute("SELECT value FROM settings WHERE key='order_seq'")
        row = c.fetchone()
        seq = int(row[0]) + 1 if row else 1
        c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('order_seq', ?)", (str(seq),))
        order_no = f"#{seq:04d}"

    c.execute("DELETE FROM orders WHERE group_id=? AND order_date=? AND store_name=? AND status='open'",
              (group_id, orders[0][3], orders[0][4]))
    for product, quantity, unit, order_date, store_name, order_time in orders:
        c.execute("""INSERT INTO orders 
                     (group_id, user_id, product, quantity, unit, order_date, store_name, order_time, created_at, order_no) 
                     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                  (group_id, user_id, product, quantity, unit, order_date, store_name, order_time, now, order_no))
    conn.commit()
    conn.close()

    reply_lines = [f"已收到以下訂單 {order_no}：", f"日期：{orders[0][3]}", f"店家：{orders[0][4]}"]
    for product, quantity, unit, *_ in orders:
        if unit == "半斤" and quantity == 0.5:
            reply_lines.append(f"• {product} 半斤")
        elif unit == "" and quantity == 1 and ("*" in product or "×" in product):
            reply_lines.append(f"• {product}")
        else:
            reply_lines.append(f"• {product} {quantity}{unit or ''}")
    reply = "\n".join(reply_lines)

    line_bot_api.reply_message(event.reply_token, TextSendMessage(text=reply))

    if get_auto_summary() and SUMMARY_GROUP_ID:
        try:
            line_bot_api.push_message(SUMMARY_GROUP_ID, TextSendMessage(text=f"【新訂單】\n群組：{group_id}\n{reply}"))
        except:
            pass

@app.route("/export/all")
def export_all():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT order_no, group_id, product, quantity, unit, order_date, store_name, created_at FROM orders ORDER BY created_at")
    rows = c.fetchall()
    conn.close()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "訂單"
    ws.append(["訂單號碼", "群組ID", "產品", "數量", "單位", "日期", "店家", "建立時間"])
    for r in rows:
        ws.append(r)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, download_name="orders.xlsx", as_attachment=True)

if __name__ == "__main__":
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
