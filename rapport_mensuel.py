import pyodbc
import smtplib
from zk import ZK
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from datetime import datetime
import calendar

# --- CONFIGURATION ---
DB_PATH      = r"C:\Program Files (x86)\ZKTeco\ZKAccess3.5\Access.mdb"
DEVICE_IP    = '192.168.2.200'
DEVICE_PORT  = 4370

SMTP_SERVER      = "mail.mobitcom.net"
SMTP_PORT        = 465
SENDER_EMAIL     = "noreply@mobitcom.net"
SENDER_PASSWORD  = "Noreply@2026"
RECIPIENT_EMAILS = ["elkdioui@mobitcom.net", "alloussi@mobitcom.net", "akhdari@mobitcom.net"]

# --- TIME RANGE: 1st of month 07:00 → last day of month 22:00 ---
today      = datetime.now().date()
first_day  = today.replace(day=1)
last_day   = today.replace(day=calendar.monthrange(today.year, today.month)[1])
START      = datetime(first_day.year, first_day.month, first_day.day, 7,  0, 0)
END        = datetime(last_day.year,  last_day.month,  last_day.day,  22, 0, 0)
MONTH_NAME = today.strftime("%B %Y")
SUBJECT    = f"Rapport Mensuel - {MONTH_NAME}"


def get_from_database(start, end):
    records = set()
    try:
        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            f'DBQ={DB_PATH};'
        )
        conn   = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        query  = f"""
            SELECT u.name, c.CHECKTIME
            FROM CHECKINOUT AS c
            INNER JOIN USERINFO AS u ON c.USERID = u.USERID
            WHERE c.CHECKTIME >= #{start}# AND c.CHECKTIME < #{end}#
            ORDER BY c.CHECKTIME
        """
        cursor.execute(query)
        for row in cursor.fetchall():
            name      = row[0]
            timestamp = row[1].strftime("%Y-%m-%d %H:%M:%S") if isinstance(row[1], datetime) else str(row[1])
            records.add((name, timestamp))
        conn.close()
        print(f"  → {len(records)} enregistrements depuis la base de données.")
    except Exception as e:
        print(f"  ⚠ Erreur base de données: {e}")
    return records


def get_from_device(start, end):
    records = set()
    conn    = None
    try:
        zk   = ZK(DEVICE_IP, port=DEVICE_PORT, timeout=5)
        conn = zk.connect()
        users    = conn.get_users()
        user_map = {str(u.user_id): u.name for u in users}
        for att in conn.get_attendance():
            if start <= att.timestamp <= end:
                name      = user_map.get(str(att.user_id), f"Inconnu (ID:{att.user_id})")
                timestamp = att.timestamp.strftime("%Y-%m-%d %H:%M:%S")
                records.add((name, timestamp))
        print(f"  → {len(records)} enregistrements depuis la pointeuse.")
    except Exception as e:
        print(f"  ⚠ Erreur pointeuse: {e}")
    finally:
        if conn:
            conn.disconnect()
    return records


def create_html_table(rows):
    if not rows:
        return "<p>Aucun enregistrement trouvé pour cette période.</p>"

    html  = "<table border='1' style='border-collapse:collapse; font-family:Arial; font-size:13px;'>"
    html += "<tr style='background-color:#2E86AB; color:white;'>"
    html += "<th style='padding:8px;'>Nom</th><th style='padding:8px;'>Heure de Pointage</th>"
    html += "</tr>"

    current_day = None
    row_index   = 0
    for (name, timestamp) in rows:
        day = timestamp[:10]
        # Add a day separator row
        if day != current_day:
            current_day = day
            html += f"<tr style='background-color:#2E86AB; color:white;'>"
            html += f"<td colspan='2' style='padding:6px; text-align:center;'><b>{day}</b></td>"
            html += "</tr>"
            row_index = 0
        bg    = "#f2f2f2" if row_index % 2 == 0 else "#ffffff"
        html += f"<tr style='background-color:{bg};'>"
        html += f"<td style='padding:8px;'>{name}</td>"
        html += f"<td style='padding:8px;'>{timestamp}</td>"
        html += "</tr>"
        row_index += 1

    html += f"</table><br><p><b>Total : {len(rows)} pointage(s)</b></p>"
    return html


def send_email(html_content):
    msg            = MIMEMultipart('alternative')
    msg['From']    = SENDER_EMAIL
    msg['To']      = ", ".join(RECIPIENT_EMAILS)
    msg['Subject'] = SUBJECT
    body = f"""
    <html><body>
    <h2 style='color:#2E86AB;'>{SUBJECT}</h2>
    <p>Période : <b>{START.strftime("%d/%m/%Y")}</b> à <b>{END.strftime("%d/%m/%Y")}</b></p>
    {html_content}
    <br><p><i>Rapport automatique - Système de Pointage ZKTeco</i></p>
    </body></html>
    """
    msg.attach(MIMEText(body, 'html'))
    server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=10)
    server.login(SENDER_EMAIL, SENDER_PASSWORD)
    server.send_message(msg)
    server.quit()


def main():
    print(f"Rapport Mensuel: {START} → {END}")
    db_records     = get_from_database(START, END)
    device_records = get_from_device(START, END)
    merged         = sorted(db_records | device_records, key=lambda x: x[1])
    print(f"  → {len(merged)} enregistrements uniques.")
    send_email(create_html_table(merged))
    print("✅ Rapport mensuel envoyé!")

if __name__ == "__main__":
    main()
