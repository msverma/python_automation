import os
import smtplib
from email.message import EmailMessage

from dotenv import load_dotenv      # pip install python-dotenv

load_dotenv()                       # reads GMAIL_ADDRESS and GMAIL_APP_PASSWORD from the .env file


def sendMail():
    EMAIL_USER = os.environ.get('GMAIL_ADDRESS')
    EMAIL_PASS = os.environ.get('GMAIL_APP_PASSWORD', '').replace(' ', '')
    if not EMAIL_USER or not EMAIL_PASS:
        print("❌ Missing GMAIL_ADDRESS or GMAIL_APP_PASSWORD in the .env file")
        return

    file_name = 'sales_chart.xlsx'
    file_path = os.path.join(r'D:\JN\proejct2', file_name) # put your file path here
    receiver_email = 'madhusu@gmail.com' #put your receiver email here
    subject = f'File Delivery: {file_name}'
    body = f'Hi Fahad,\n\nPlease find attached the file: {file_name}\n\nBest regards,\nYour Python Script'

    msg = EmailMessage()
    msg['Subject'] = subject
    msg['From'] = EMAIL_USER
    msg['To'] = receiver_email
    msg.set_content(body)

    try:
        with open(file_path, 'rb') as f:
            file_data = f.read()
        msg.add_attachment(file_data, maintype='application',
                           subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           filename=file_name)
    except FileNotFoundError:
        print(f"❌ File not found: {file_path}")
        return

    try:
        with smtplib.SMTP('smtp.gmail.com', 587, timeout=60) as smtp:
            smtp.starttls()
            smtp.login(EMAIL_USER, EMAIL_PASS)
            smtp.send_message(msg)
        print(f"✅ Email sent successfully to {receiver_email}")
    except smtplib.SMTPAuthenticationError:
        print("❌ Login rejected. Use the 16-character app password (not your normal password) and a Gmail address.")
    except Exception as e:
        print(f"❌ Failed to send email: {e}")


# 🚀 Call the function
sendMail()