import os
import re
import imaplib
import email
from email.header import decode_header
from datetime import datetime
import json
import asyncio
from robot_logic import (
    process_json_task,
    send_custom_email,
    REPORT_EMAIL,
    TEST_MODE,
    TEST_EMAIL,
    DRY_RUN,
)
from dotenv import load_dotenv

load_dotenv()

IMAP_SERVER = os.getenv("IMAP_SERVER", "imap.mail.ru")
EMAIL_USER = os.getenv("ROBOT_EMAIL", "")
EMAIL_PASS = os.getenv("ROBOT_PASS", "")

INCOMING_KP_DIR = os.path.join("reports", "Входящие_КП")
os.makedirs(INCOMING_KP_DIR, exist_ok=True)

NOTIFIED_IDS_FILE = os.path.join("reports", "notified_kp_messages.json")


def decode_mime_str(header_value):
    if not header_value:
        return ""
    decoded_parts = decode_header(header_value)
    result = ""
    for part, encoding in decoded_parts:
        if isinstance(part, bytes):
            result += part.decode(encoding or "utf-8", errors="ignore")
        else:
            result += part
    return result


def sanitize_folder_name(name):

    return re.sub(r'[\\/*?:"<>|]', "_", name).strip()


def load_notified_ids():
    if not os.path.exists(NOTIFIED_IDS_FILE):
        return set()
    try:
        with open(NOTIFIED_IDS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return set(data) if isinstance(data, list) else set()
    except Exception:
        return set()


def save_notified_id(msg_id):
 
    if not msg_id:
        return
    os.makedirs(os.path.dirname(NOTIFIED_IDS_FILE), exist_ok=True)
    ids = load_notified_ids()
    if msg_id not in ids:
        ids.add(msg_id)
        with open(NOTIFIED_IDS_FILE, "w", encoding="utf-8") as f:
            json.dump(list(ids), f, ensure_ascii=False, indent=2)


def notify_kp_reply(from_addr, subject, target_dir, saved_filepaths, msg_id=""):
   
    if msg_id and msg_id in load_notified_ids():
        print(f"[УВЕДОМЛЕНИЕ КП] Пропуск дубля для Message-ID: {msg_id}")
        return

    clean_subject = re.sub(
        r"^(?:Re:\s*)?\[ТЕСТ\s*\|\s*Реальный получатель:\s*[^\]]+\]\s*",
        "",
        subject,
        flags=re.IGNORECASE,
    ).strip()

    notify_subject = f"Поступил ответ с КП: {clean_subject or subject}"
    files_list = "\n".join(f"  - {os.path.basename(p)}" for p in saved_filepaths) or "  (нет вложений)"
    received_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    body_text = (
        f"Получен ответ на запрос коммерческого предложения.\n\n"
        f"Отправитель: {from_addr}\n"
        f"Тема письма: {subject}\n"
        f"Время получения: {received_at}\n"
        f"Папка сохранения: {os.path.abspath(target_dir)}\n"
        f"Сохранённые файлы:\n{files_list}\n"
    )

    body_html = (
        f"<p>Получен ответ на запрос коммерческого предложения.</p>"
        f"<ul>"
        f"<li><b>Отправитель:</b> {from_addr}</li>"
        f"<li><b>Тема письма:</b> {subject}</li>"
        f"<li><b>Время получения:</b> {received_at}</li>"
        f"<li><b>Папка сохранения:</b> {os.path.abspath(target_dir)}</li>"
        f"</ul>"
        f"<p><b>Сохранённые файлы:</b><br>{'<br>'.join(os.path.basename(p) for p in saved_filepaths) or 'нет вложений'}</p>"
    )

    
    attachment_to_send = saved_filepaths[0] if saved_filepaths else None

    target_recipient = TEST_EMAIL if TEST_MODE else REPORT_EMAIL
    ok, err = send_custom_email(
        target_email=target_recipient,
        subject=notify_subject,
        body=body_text,
        attachment_path=attachment_to_send,
        html_body=body_html,
    )

    if ok:
        if not DRY_RUN and msg_id:
            save_notified_id(msg_id)
        print(f"[УВЕДОМЛЕНИЕ КП] Отправлено на {target_recipient} по теме '{notify_subject}'")
    else:
        print(f"[УВЕДОМЛЕНИЕ КП] Ошибка отправки на {target_recipient}: {err}")


def fetch_unseen_emails():
    """Проверяет почту: забирает JSON-заявки из 1С и сортирует ответные КП от поставщиков"""
    tasks = []
    mail = imaplib.IMAP4_SSL(IMAP_SERVER)
    mail.login(EMAIL_USER, EMAIL_PASS)
    mail.select("inbox")

    status, messages = mail.search(None, "(UNSEEN)")
    if status != "OK" or not messages[0]:
        mail.logout()
        return tasks

    for num in messages[0].split():
        _, msg_data = mail.fetch(num, "(RFC822)")
        raw_email = msg_data[0][1]
        msg = email.message_from_bytes(raw_email)

        subject = decode_mime_str(msg.get("Subject", ""))
        from_addr = decode_mime_str(msg.get("From", ""))
        msg_id = (msg.get("Message-ID") or "").strip()
        json_found = False

        # СЦЕНАРИЙ 1: Проверяем, есть ли в письме JSON-заявка от 1С
        for part in msg.walk():
            filename = decode_mime_str(part.get_filename())
            if filename and filename.lower().endswith(".json"):
                payload = part.get_payload(decode=True)
                if payload:
                    try:
                        data = json.loads(payload.decode("utf-8-sig"))
                        tasks.append(data)
                        json_found = True
                        print(f"[ПОЧТА] Получен файл заявки 1С: {filename}")
                    except Exception as e:
                        print(f"[ПОЧТА] Ошибка чтения JSON {filename}: {e}")

        if json_found:
            mail.store(num, "+FLAGS", "\\Seen")
            continue

        # СЦЕНАРИЙ 2: Проверяем, является ли письмо ответом на наш запрос КП
        if "запрос коммерческого предложения" in subject.lower() or "запрос кп" in subject.lower():
            match = re.search(r"Запрос КП №\s*(.+?)\s*\(", subject, re.IGNORECASE)
            folder_title = match.group(1) if match else subject
            safe_folder = sanitize_folder_name(folder_title)

            target_dir = os.path.join(INCOMING_KP_DIR, safe_folder)
            os.makedirs(target_dir, exist_ok=True)

            saved_filepaths = []
            for part in msg.walk():
                filename = decode_mime_str(part.get_filename())
                if not filename or filename.lower().endswith(".json"):
                    continue
                
                if filename.lower() == "sladunitsa_logo.png":
                    continue

                payload = part.get_payload(decode=True)
                if payload:
                    safe_filename = sanitize_folder_name(filename)
                    filepath = os.path.join(target_dir, safe_filename)
                    with open(filepath, "wb") as f:
                        f.write(payload)
                    saved_filepaths.append(filepath)
                    print(
                        f"[СОРТИРОВЩИК КП] Сохранен файл '{safe_filename}' "
                        f"в папку '{target_dir}' от {from_addr}"
                    )

            if saved_filepaths:
                notify_kp_reply(
                    from_addr=from_addr,
                    subject=subject,
                    target_dir=target_dir,
                    saved_filepaths=saved_filepaths,
                    msg_id=msg_id,
                )
                mail.store(num, "+FLAGS", "\\Seen")

    mail.logout()
    return tasks


async def check_mail_loop():
    
    try:
        while True:
            try:
                tasks = await asyncio.to_thread(fetch_unseen_emails)
                for task_data in tasks:
                    await asyncio.to_thread(process_json_task, task_data)
            except Exception as e:
                print(f"[ОШИБКА ПОЧТЫ] {e}")

            await asyncio.sleep(30)
    except asyncio.CancelledError:
        print("[SYSTEM] Задача проверки почты остановлена.")