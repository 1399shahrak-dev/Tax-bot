import os
import asyncio
from threading import Thread
from flask import Flask
import pandas as pd
from openpyxl import load_workbook
from rubika_bot_api.api import Robot

# توکن از محیط خوانده می‌شود
BOT_TOKEN = os.environ.get("BOT_TOKEN", "DAEIGA0NLXEOLGEINSBTFXDLOLGTAKOVHXDJTYVGNUKRIMCNNUYWAEZTCVMUVEIM")
TEMPLATE_FILE = "Electronics_books_template.xlsx"
bot = Robot(token=BOT_TOKEN)

# --- بخش Flask برای زنده نگه داشتن سرویس رایگان ---
app = Flask('')
@app.route('/')
def home():
    return "Bot is alive!"
def run_web():
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 8080)))
def keep_alive():
    t = Thread(target=run_web)
    t.start()
# --------------------------------------------------

@bot.on_message()
async def handle_message(bot_instance, message_context):
    if message_context.file:
        await message_context.reply("⏳ فایل دریافت شد. در حال پردازش...")
        # دریافت فایل (متد ممکن است بر اساس نسخه کتابخانه متفاوت باشد)
        file_path = await message_context.download_file() 
        output_file = process_invoice_file(file_path)
        if output_file:
            await message_context.reply_file(output_file, caption="✅ دفتر پر شد. فایل آماده است.")
        else:
            await message_context.reply("❌ خطا در پردازش فایل. لطفاً دوباره تلاش کنید.")
    else:
        await message_context.reply("لطفاً فایل اکسل فاکتورها را ارسال کنید.")

def process_invoice_file(input_path):
    try:
        df = pd.read_excel(input_path)
        df['تاریخ'] = df['تاریخ صدور صورتحساب'].astype(str).str.extract(r'(\d{4}/\d{2}/\d{2})')
        
        corrected = set(df[df['شماره صورتحساب مرجع'].notna() & (df['شماره صورتحساب مرجع'].astype(str).str.strip() != '')]['شماره صورتحساب مرجع'].astype(str))
        def keep(row):
            tax_id = str(row['شماره منحصربفرد مالیاتی'])
            ref = row['شماره صورتحساب مرجع']
            if pd.notna(ref) and str(ref).strip() not in ('', 'nan'):
                return True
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
            if vat > 0:
                entries.append((date, COA['vat'], f'مالیات ارزش افزوده فروش به {customer}', 0, vat))
        
        wb = load_workbook(TEMPLATE_FILE)
        ws = wb['Sheet1']
        for i, (date, acc, desc, d, c) in enumerate(entries, start=2):
            ws.cell(i, 1, i - 1)
            ws.cell(i, 2, date)
            ws.cell(i, 3, acc[0])
            ws.cell(i, 4, acc[1])
            ws.cell(i, 5, acc[2])
            ws.cell(i, 6, acc[3])
            ws.cell(i, 7, desc)
            ws.cell(i, 8, d)
            ws.cell(i, 9, c)
            
        output_path = f"daftar_por_{pd.Timestamp.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        wb.save(output_path)
        return output_path
    except Exception as e:
        print(f"Error: {e}")
        return None

if __name__ == "__main__":
    keep_alive()
    print("ربات روشن شد...")
    asyncio.run(bot.run())
