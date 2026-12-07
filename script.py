import os
import pandas as pd
import smtplib
import time
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

def run_sender():
    # 1. جلب البيانات السرية ومدة الانتظار من بيئة العمل بأمان
    sender_email = os.environ.get("SENDER_EMAIL")
    app_password = os.environ.get("APP_PASSWORD")
    wait_time = int(os.environ.get("WAIT_TIME", 30))  # القيمة الافتراضية 30 ثانية إذا لم تحددها

    # أسماء الملفات الثابتة داخل المستودع
    excel_file = "recipients.xlsx"  # أو recipients.csv
    pdf_file = "Bewerbung_Pflegefachfrau_Basma Filali.pdf"

    # التحقق من وجود الملفات
    if not os.path.exists(excel_file):
        print(f"❌ خطأ: ملف المستلمين {excel_file} غير موجود!")
        return

    # 2. قراءة ملف المستلمين
    try:
        if excel_file.endswith('.csv'):
            try:
                df = pd.read_csv(excel_file, encoding='utf-8')
            except UnicodeDecodeError:
                df = pd.read_csv(excel_file, encoding='latin-1')
        else:
            df = pd.read_excel(excel_file)
        
        df.columns = [str(c).strip().lower() for c in df.columns]
    except Exception as e:
        print(f"❌ خطأ في قراءة ملف المستلمين: {str(e)}")
        return

    # التحقق من الأعمدة
    required_cols = ['email', 'subject', 'name', 'body_text']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        print(f"❌ الملف يفتقد للأعمدة التالية: {', '.join(missing_cols)}")
        return

    # 3. قراءة ملف الـ PDF إذا كان موجوداً
    pdf_data = None
    if os.path.exists(pdf_file):
        with open(pdf_file, 'rb') as f:
            pdf_data = f.read()
        print("📎 تم العثور على ملف PDF وسيتم إرفاقه.")
    else:
        print("⚠️ لم يتم العثور على ملف PDF، سيتم الإرسال بدونه.")

    total = len(df)
    print(f"🚀 بدء إرسال {total} رسالة...")

    # 4. حلقة الإرسال
    for index, row in df.iterrows():
        curr = index + 1
        print(f"📧 [{curr}/{total}] جاري الإرسال إلى: {row['email']}")

        try:
            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = str(row['email']).strip()
            msg['Subject'] = str(row['subject'])
            
            body = f"{row['name']},\n\n{row['body_text']}"
            msg.attach(MIMEText(body, 'plain', 'utf-8'))
            
            if pdf_data:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(pdf_data) 
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', f"attachment; filename={pdf_file}")
                msg.attach(part)

            with smtplib.SMTP('smtp.gmail.com', 587) as server:
                server.starttls()
                server.login(sender_email, app_password)
                server.send_message(msg)
            
            print(f"✅ تم الإرسال بنجاح إلى: {row['email']}")

        except Exception as e:
            print(f"❌ فشل الإرسال إلى {row['email']} | السبب: {str(e)}")

        # الانتظار بين الرسائل (إلا في الرسالة الأخيرة)
        if curr < total:
            print(f"⏳ انتظار {wait_time} ثانية...")
            time.sleep(wait_time)

    print("✨ تم الانتهاء من القائمة بالكامل!")

if __name__ == "__main__":
    run_sender()
