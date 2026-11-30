import os
import time
import requests
import pandas as pd
from openpyxl import load_workbook
from threading import Thread
from flask import Flask

BOT_TOKEN = os.environ.get("BOT_TOKEN", "")
BASE_URL = f"https://botapi.rubika.ir/v3/bot{BOT_TOKEN}/"
TEMPLATE_FILE = "Electronics_books_template.xlsx"

# --- بخش Flask برای زنده نگه داشتن سرور ---
app = Flask('')
@app.route('/')
def home():
    return "Bot is alive!"
def run_web():
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 8080)))
def keep_alive():
    t = Thread(target=run_web)
    t.start()

# --- توابع ارتباط مستقیم با روبیکا ---
def get_updates(offset_id=None):
    payload = {}
    if offset_id:
        payload['offset_id'] = offset_id
    try:
        res = requests.post(BASE_URL + "getUpdates", json=payload, timeout=10)
        return res.json()
    except Exception:
        return None

def send_message(chat_id, text):
    requests.post(BASE_URL + "sendMessage", json={"chat_id": chat_id, "text": text})

def download_file(file_id):
    res = requests.post(BASE_URL + "getFile", json={"file_id": file_id}).json()
    if res.get('status') == 'OK':
        url = res['data']['download_url']
        file_path = f"input_{file_id}.xlsx"
        with requests.get(url, stream=True) as r:
            with open(file_path, 'wb') as f:
                for chunk in r.iter_content(chunk_size=8192):
                    f.write(chunk)
        return file_path
    return None

def send_file(chat_id, file_path, caption):
    with open(file_path, 'rb') as f:
        requests.post(BASE_URL + "sendFile", data={'chat_id': chat_id, 'text': caption}, files={'file': (file_path, f)})

# --- پردازش اکسل ---
def process_invoice_file(input_path):
    try:
        df = pd.read_excel(input_path)
        df['تاریخ'] = df['تاریخ صدور صورتحساب'].astype(str).str.extract(r'(\d{4}/\d{2}/\d{2})')
        corrected = set(df[df['شماره صورتحساب مرجع'].notna() & (df['شماره صورتحساب مرجع'].astype(str).str.strip() != '')]['شماره صورتحساب مرجع'].astype(str))
        def keep(row):
            tax_id = str(row['شماره منحصربفرد مالیاتی'])
            ref = row['شماره صورتحساب مرجع']
            if pd.notna(ref) and str(ref).strip() not in ('', 'nan'): return True
            return tax_id not in corrected
        df = df[df.apply(keep, axis=1)]
        
        invoices = df.groupby('شماره منحصربفرد مالیاتی').agg({
            'شماره صورتحساب': 'first', 'نام طرف حساب': 'first', 'تاریخ': 'first', 
            'نحوه تسویه': 'first', 'مجموع مبلغ قبل از تخفیف': 'first', 
            'مجموع مبلغ مالیات': 'first', 'مجموع صورتحساب': 'first',
        }).reset_index()
        
        COA = {
            'cash': ('111', 'موجودی نقد و بانک', '1111', 'موجودی نقد'),
            'ar': ('12', 'حساب‌های دریافتنی', '1211', 'حساب‌های دریافتنی تجاری'),
            'sales': ('41', 'درآمد فروش', '4111', 'فروش کالا'),
            'vat': ('22', 'مالیات و عوارض', '2211', 'مالیات بر ارزش افزوده پرداختنی'),
        }
        
        entries = []
        for _, inv in invoices.iterrows():
            date = inv['تاریخ']
            customer = inv['نام طرف حساب']
            pre_vat = int(inv['مجموع مبلغ قبل از تخفیف'] or 0)
            vat = int(inv['مجموع مبلغ مالیات'] or 0)
            total = int(inv['مجموع صورتحساب'] or 0)
            settle = str(inv['نحوه تسویه'] or 'نقد')
            debit = COA['cash'] if 'نقد' in settle else COA['ar']
            entries.append((date, debit, f'فروش به {customer} - فاکتور {inv["شماره صورتحساب"]}', total, 0))
            entries.append((date, COA['sales'], f'فروش کالا به {customer}', 0, pre_vat))
            if vat > 0: entries.append((date, COA['vat'], f'مالیات ارزش افزوده فروش به {customer}', 0, vat))
        
        wb = load_workbook(TEMPLATE_FILE)
        ws = wb['Sheet1']
        for i, (date, acc, desc, d, c) in enumerate(entries, start=2):
            ws.cell(i, 1, i - 1); ws.cell(i, 2, date); ws.cell(i, 3, acc[0]); ws.cell(i, 4, acc[1])
            ws.cell(i, 5, acc[2]); ws.cell(i, 6, acc[3]); ws.cell(i, 7, desc); ws.cell(i, 8, d); ws.cell(i, 9, c)
            
        output_path = f"daftar_por_{pd.Timestamp.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        wb.save(output_path)
        return output_path
    except Exception as e:
        print(f"Process Error: {e}")
        return None

# --- حلقه اصلی ---
def main():
    print("Bot is starting...")
    last_update_id = None
    while True:
        try:
            updates = get_updates(offset_id=last_update_id)
            if updates and updates.get('status') == 'OK' and 'new_messages' in updates['data']:
                for msg in updates['data']['new_messages']:
                    last_update_id = msg['message_id']
                    if 'file' in msg:
                        chat_id = msg['chat_id']
                        send_message(chat_id, "⏳ فایل دریافت شد. در حال پردازش...")
                        file_path = download_file(msg['file']['file_id'])
                        if file_path:
                            output_file = process_invoice_file(file_path)
                            if output_file: send_file(chat_id, output_file, "✅ دفتر پر شد. فایل آماده است.")
                            else: send_message(chat_id, "❌ خطا در پردازش فایل.")
                        else: send_message(chat_id, "❌ خطا در دانلود فایل.")
                    else:
                        send_message(msg['chat_id'], "لطفاً فایل اکسل فاکتورها را ارسال کنید.")
        except Exception:
            pass
        time.sleep(2)

if __name__ == "__main__":
    keep_alive()
    main()
