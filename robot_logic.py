import os
import re
import time
import random
import smtplib
import zipfile
import openpyxl
import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from datetime import datetime
from collections import Counter
import pandas as pd
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from dotenv import load_dotenv

load_dotenv()

def env_bool(name, default=False):
    return os.getenv(name, str(default)).strip().lower() in ("1", "true", "yes", "on")

SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.mail.ru")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))
ROBOT_EMAIL = os.getenv("ROBOT_EMAIL", "")
ROBOT_PASS = os.getenv("ROBOT_PASS", "")

REPORT_EMAIL = os.getenv("REPORT_EMAIL", "")
TEST_EMAIL = os.getenv("TEST_EMAIL", "")

TEST_MODE = env_bool("TEST_MODE", True)
DRY_RUN = env_bool("DRY_RUN", False)

EXCEL_TEMPLATE_PATH = "templates/kp_attachment_template.xlsx"
DOCX_TEMPLATE_PATH = "templates/Шаблон письма для отправки.docx"
LOGO_CACHE_PATH = "templates/sladunitsa_logo.png"

HEADLESS_MODE = env_bool("HEADLESS_MODE", False)

def send_custom_email(target_email, subject, body, attachment_path=None, reply_to=None, html_body=None, inline_logo_path=None):
    print(f"[DEBUG SEND] вызов для {target_email} | DRY_RUN={DRY_RUN} | TEST_MODE={TEST_MODE} | att={attachment_path}")
    
    actual_recipient = target_email
    actual_subject = subject
    actual_body = body
    actual_html = html_body

    if TEST_MODE:
        actual_recipient = TEST_EMAIL
        actual_subject = f"[ТЕСТ | Реальный получатель: {target_email}] {subject}"
        actual_body = (
            f"=== ТЕСТОВЫЙ РЕЖИМ ===\n"
            f"В боевом режиме письмо ушло бы на: {target_email}\n"
            f"======================\n\n{body}"
        )
        if html_body:
            banner = (
                f'<div style="background:#fff3cd;border:1px solid #ffeeba;padding:10px;margin-bottom:15px;font-family:Arial;">'
                f'<strong>ТЕСТОВЫЙ РЕЖИМ:</strong> в боевом режиме письмо ушло бы на <code>{target_email}</code>'
                f'</div>'
            )
            actual_html = html_body.replace("<body>", f"<body>{banner}").replace(
                '<body style="font-family: Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.5;">',
                f'<body style="font-family: Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.5;">{banner}'
            )

    if DRY_RUN:
        os.makedirs("reports/test_emails", exist_ok=True)
        safe_name = re.sub(r'[\\/*?:"<>|@]', "_", target_email)
        filename = f"reports/test_emails/{datetime.now().strftime('%H%M%S')}_{safe_name}.txt"
        with open(filename, "w", encoding="utf-8") as f:
            f.write(f"TO: {target_email}\n")
            f.write(f"SUBJECT: {subject}\n")
            f.write(f"REPLY-TO: {reply_to}\n")
            f.write(f"ATTACHMENT: {attachment_path}\n")
            f.write("-" * 40 + "\n")
            f.write(body)
        print(f"[DRY RUN] Письмо для {target_email} сохранено в {filename}")
        return True, ""

   
    msg = MIMEMultipart("mixed")
    msg["From"] = ROBOT_EMAIL
    msg["To"] = actual_recipient
    msg["Subject"] = actual_subject
    if reply_to:
        msg["Reply-To"] = reply_to

    if actual_html:
        
        msg_related = MIMEMultipart("related")
        msg_alt = MIMEMultipart("alternative")
        msg_alt.attach(MIMEText(actual_body, "plain", "utf-8"))
        msg_alt.attach(MIMEText(actual_html, "html", "utf-8"))
        msg_related.attach(msg_alt)

        if inline_logo_path and os.path.exists(inline_logo_path):
            with open(inline_logo_path, "rb") as img_f:
                img = MIMEImage(img_f.read())
                img.add_header("Content-ID", "<sladunitsa_logo>")
                img.add_header("Content-Disposition", "inline", filename="sladunitsa_logo.png")
                msg_related.attach(img)

        msg.attach(msg_related)
    else:
        msg.attach(MIMEText(actual_body, "plain", "utf-8"))

    
    if attachment_path and os.path.exists(attachment_path):
        with open(attachment_path, "rb") as f:
            part = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header(
                "Content-Disposition",
                "attachment",
                filename=("utf-8", "", os.path.basename(attachment_path))
            )
            msg.attach(part)

    try:
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(ROBOT_EMAIL, ROBOT_PASS)
        server.send_message(msg)
        server.quit()
        if TEST_MODE:
            print(f"[TEST MODE] Письмо для {target_email} перенаправлено на {TEST_EMAIL}")
        return True, ""
    except Exception as e:
        error_msg = f"Ошибка отправки на {actual_recipient}: {e}"
        print(f"[ОШИБКА ПОЧТЫ] {error_msg}")
        return False, error_msg


def ensure_logo_extracted():
    
    if os.path.exists(LOGO_CACHE_PATH):
        return LOGO_CACHE_PATH
    if os.path.exists(DOCX_TEMPLATE_PATH):
        os.makedirs(os.path.dirname(LOGO_CACHE_PATH), exist_ok=True)
        with zipfile.ZipFile(DOCX_TEMPLATE_PATH, "r") as z:
            for name in z.namelist():
                if name.startswith("word/media/"):
                    with open(LOGO_CACHE_PATH, "wb") as f:
                        f.write(z.read(name))
                    return LOGO_CACHE_PATH
    return None


def build_kp_excel_attachment(task_data: dict, line_item: dict) -> str:
    
    os.makedirs("reports/temp_attachments", exist_ok=True)
    req_num = re.sub(r'[\\/*?:"<>|]', "_", str(task_data.get("requestNumber", "ZAPROS")))
    item_short = re.sub(r'[\\/*?:"<>|]', "_", str(line_item.get("name", "Tovar")))[:40]
    output_path = f"reports/temp_attachments/Запрос_КП_{req_num}_{item_short}.xlsx"

    wb = openpyxl.load_workbook(EXCEL_TEMPLATE_PATH)
    ws = wb["Sheet1"]

    
    full_name = line_item.get("fullName") or line_item.get("name", "")
    spec = line_item.get("specification", "")
    if spec and spec not in full_name:
        full_name = f"{full_name} ({spec})"

    ws.cell(row=2, column=1, value=full_name)                   # Наименование
    ws.cell(row=2, column=2, value=line_item.get("unit", ""))   # Ед.изм
    ws.cell(row=2, column=3, value=line_item.get("quantity", ""))  # Кол-во

    wb.save(output_path)
    return output_path


def build_kp_email_parts(task_data: dict, line_item: dict):
    
    org = task_data.get("organization", "ООО «Сладуница»")
    req_num = task_data.get("requestNumber", "")
    item_name = line_item.get("name", "Товар")
    full_name = line_item.get("fullName") or item_name

    
    desc_parts = []
    if line_item.get("specification"):
        desc_parts.append(f"характеристики: {line_item['specification']}")
    if line_item.get("quantity") and line_item.get("unit"):
        desc_parts.append(f"объём: {line_item['quantity']} {line_item['unit']}")
    if task_data.get("deliveryTerms"):
        addr = f" ({task_data['deliveryAddress']})" if task_data.get("deliveryAddress") else ""
        desc_parts.append(f"доставка: {task_data['deliveryTerms']}{addr}")
    if task_data.get("paymentTerms"):
        desc_parts.append(f"оплата: {task_data['paymentTerms']}")
    if task_data.get("quoteDeadline"):
        desc_parts.append(f"срок предоставления КП: до {task_data['quoteDeadline']}")
    if task_data.get("comment"):
        desc_parts.append(task_data["comment"])

    short_description = "; ".join(desc_parts) + "." if desc_parts else ""

    contact_name = task_data.get("buyerContactName", "Отдел закупок")
    contact_phone = task_data.get("buyerContactPhone", "")
    table_link = task_data.get("tableLink", "")  # Если в будущем в JSON появится ссылка на таблицу 1С

    
    subject = f"Запрос коммерческого предложения {item_name} (№ {req_num}) для ООО «Сладуница»"

    if table_link:
        action_line_plain = (
            f"Прошу заполнить данные по ссылке {table_link} или воспользоваться вложенным файлом "
            f"(без изменения порядка колонок и прикрепить в ответном письме)."
        )
        action_line_html = (
            f'Прошу заполнить данные по <a href="{table_link}">ссылке</a> или воспользоваться вложенным файлом '
            f'(без изменения порядка колонок и прикрепить в ответном письме).'
        )
    else:
        action_line_plain = (
            "Прошу заполнить таблицу во вложении без изменения порядка колонок и прикрепить её в ответном письме."
        )
        action_line_html = (
            "Прошу заполнить таблицу во вложении без изменения порядка колонок и прикрепить её в ответном письме."
        )

    plain_body = (
        f"Добрый день!\n"
        f"Наша компания планирует закупку {full_name}. {short_description}\n"
        f"В связи с этим мы ищем надежного партнера и просим вас предоставить коммерческое предложение.\n"
        f"{action_line_plain}\n\n"
        f"С уважением,\n"
        f"{contact_name}\n"
        f"Отдел снабжения\n"
        f"Кондитерская фабрика «Сладуница»\n"
        f"Россия, 644031, г. Омск, ул. Звездова, 129\n"
        f"тел.: {contact_phone}; сайт: sladunitsa.ru\n"
    )

    html_body = f"""
    <html>
      <body style="font-family: Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.5;">
        <p>Добрый день!</p>
        <p>
          Наша компания планирует закупку <strong>{full_name}</strong>. {short_description}<br>
          В связи с этим мы ищем надежного партнера и просим вас предоставить коммерческое предложение.<br>
          {action_line_html}
        </p>
        <br>
        <table cellpadding="0" cellspacing="0" border="0" style="font-family: Arial, sans-serif; font-size: 13px; color: #333333;">
          <tr>
            <td style="padding-bottom: 10px;">
              <img src="cid:sladunitsa_logo" alt="Сладуница" width="220" style="display: block; border: 0;">
            </td>
          </tr>
          <tr>
            <td>
              С уважением,<br>
              <strong>{contact_name}</strong><br>
              Отдел снабжения<br>
              Кондитерская фабрика «Сладуница»<br>
              Россия, 644031, г. Омск, ул. Звездова, 129<br>
              тел.: {contact_phone}; сайт: <a href="https://sladunitsa.ru" style="color: #7b1e3a;">sladunitsa.ru</a>
            </td>
          </tr>
        </table>
      </body>
    </html>
    """

    return subject, plain_body, html_body

def extract_contacts(html_code):
    
    raw_emails = re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', html_code)
    
    
    junk_domains = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.js', '.css', 'sentry.io', 'example.com')
    all_emails = [
        e.lower() for e in raw_emails 
        if not e.lower().endswith(junk_domains) and "yandex." not in e.lower() and "mail.ru" != e.lower().split('@')[-1]
    ]
    
    if not all_emails:
        all_emails = [e.lower() for e in raw_emails if not e.lower().endswith(junk_domains)]

    all_phones = re.findall(r'(?:\+7|8)[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}', html_code)

    best_email = ""
    best_phone = ""

    if all_emails:
        email_counts = Counter(all_emails)
        best_email = str(email_counts.most_common(1)[0][0])

    if all_phones:
        digits_only = ["".join(filter(str.isdigit, p)) for p in all_phones]
        valid_phones = [p for p in digits_only if len(p) == 11]
        if valid_phones:
            phone_counts = Counter(valid_phones)
            top_phone = str(phone_counts.most_common(1)[0][0])
            best_phone = f"+7 ({top_phone[1:4]}) {top_phone[4:7]}-{top_phone[7:9]}-{top_phone[9:11]}"

    return best_email, best_phone

def create_driver(headless: bool = False):
    options = uc.ChromeOptions()
    if headless:
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")
    else:
        options.add_argument("--window-size=1920,1080")

    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--lang=ru-RU")

    driver = uc.Chrome(options=options, version_main=158)
    driver.set_page_load_timeout(25)
    return driver

def process_json_task(task_data: dict):
    
    req_number = task_data.get("requestNumber", "БЕЗ_НОМЕРА")
    max_suppliers = int(task_data.get("maxSuppliers", 10))
    reply_to = task_data.get("replyToEmail", ROBOT_EMAIL)
    lines = task_data.get("lines", [])

    print(f"\n[СТАРТ ЗАЯВКИ] № {req_number} (Позиций: {len(lines)}, Лимит поставщиков: {max_suppliers})")

    found_records = []
    sent_records = []
    errors = []

    driver = None
    try:
        driver = create_driver(headless=HEADLESS_MODE)
        logo_path = ensure_logo_extracted()

        for line in lines:
            item_name = line.get("name", "Товар")
            query = line.get("searchQuery") or f"{item_name} купить оптом"
            excel_path = build_kp_excel_attachment(task_data, line)
            print(f"\n[ЗАПРОС] Позиция: {item_name} | Поиск: {query}")

            try:
                driver.set_page_load_timeout(20)
                driver.get("https://ya.ru")
                time.sleep(random.uniform(3, 7))

                search_input = driver.find_element(By.NAME, "text")
                search_input.clear()
                search_input.send_keys(query)
                search_input.send_keys(Keys.ENTER)
            except Exception as e:
                err_text = f"Позиция '{item_name}': не удалось выполнить поиск в Яндексе (возможно капча или ошибка сети): {e}"
                print(f"[ОШИБКА] {err_text}")
                errors.append(err_text)
                continue

            time.sleep(random.uniform(3, 7))
            links = driver.find_elements(By.CSS_SELECTOR, "a.Link_theme_outer, a.organic__url")

            raw_urls = []
            for link in links:
                href = link.get_attribute("href")
                if href and "yabs.yandex" not in href and "yandex." not in href and "google." not in href:
                    raw_urls.append(href)

            urls = list(dict.fromkeys(raw_urls))
            print(f"[РОБОТ] Найдено сайтов: {len(urls)}")

            suppliers_contacted = 0
            contacted_emails_for_line = set()

            for url in urls:
                if suppliers_contacted >= max_suppliers:
                    print(f"[ЛИМИТ] Достигнут максимум поставщиков ({max_suppliers}) для '{item_name}'.")
                    break

                if any(ext in url.lower() for ext in [".pdf", ".jpg", ".png", ".zip", ".docx", ".xlsx"]):
                    continue

                try:
                    print(f"  --> Проверяю: {url}")
                    driver.set_page_load_timeout(20)
                    driver.get(url)

                    time.sleep(random.uniform(3, 5))
                    found_email, found_phone = extract_contacts(driver.page_source)

                    if found_email:
                        found_records.append({
                            "Дата запроса": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Наименование запроса": query,
                            "Позиция": item_name,
                            "Найденный email": found_email,
                            "Телефон": found_phone,
                            "Найденный url": url
                        })
                        print(f"      Найдено: {found_email} | {found_phone if found_phone else '-'}")

                        # Отправляем КП, если на этот email по данной позиции еще не отправляли
                        if found_email not in contacted_emails_for_line:
                            subject, plain_body, html_body = build_kp_email_parts(task_data, line)

                            ok, err_msg = send_custom_email(
                                found_email,
                                subject,
                                plain_body,
                                attachment_path=excel_path,
                                reply_to=reply_to,
                                html_body=html_body,
                                inline_logo_path=logo_path
                            )
                            if ok:
                                send_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                contacted_emails_for_line.add(found_email)
                                suppliers_contacted += 1
                                sent_records.append(
                                    f"- Позиция: {item_name} | Кому: {found_email} (сайт: {url}) | Когда: {send_time}"
                                )
                                print(f"      [КП ОТПРАВЛЕНО] на {found_email} ({suppliers_contacted}/{max_suppliers})")
                            else:
                                errors.append(err_msg)
                    else:
                        print("      Контакты не найдены.")

                except Exception as e:
                    print(f"      [ПРОПУСК] Сайт слишком медленный или недоступен ({e})")
                finally:
                    time.sleep(random.uniform(3, 7))

        # Сохраняем локальный Excel-отчет
        if found_records:
            os.makedirs("reports", exist_ok=True)
            df_result = pd.DataFrame(found_records)
            df_result.to_excel(f"reports/report_{req_number}.xlsx", index=False)

    except Exception as e:
        critical_err = f"Критическая ошибка выполнения робота: {e}"
        print(f"[КРИТИЧЕСКАЯ ОШИБКА] {critical_err}")
        errors.append(critical_err)
    finally:
        if driver:
            print("[SELENIUM] Завершение работы браузера.")
            driver.quit()

    # Формируем и отправляем отчет на a.kornilov@sladunitsa.ru (без вложений)
    found_summary = "\n".join(
        [f"- {r['Позиция']}: {r['Найденный email']} ({r['Найденный url']})" for r in found_records]
    ) if found_records else "Ни одного контакта не найдено."

    sent_summary = "\n".join(sent_records) if sent_records else "Письма КП не отправлялись."
    error_summary = "\n".join(errors) if errors else "Ошибок нет. Обработка прошла успешно."

    report_body = f"""Отчет по итогам работы робота закупок

1. Номер заявки (requestNumber): {req_number}

2. Что найдено (всего контактов: {len(found_records)}):
{found_summary}

3. Кому и когда отправлено письмо КП (всего отправлено: {len(sent_records)}):
{sent_summary}

4. Ошибки при обработке:
{error_summary}
"""
    print(f"[ОТЧЕТ] Отправка итогового отчета на {REPORT_EMAIL}...")
    send_custom_email(REPORT_EMAIL, "Робот закупки. Результат", report_body)


def start_search(query_list, exclusions=None):
    """Оставлена для обратной совместимости при загрузке простых Excel-файлов"""
    if exclusions is None:
        exclusions = []
    pseudo_task = {
        "requestNumber": f"EXCEL-{datetime.now().strftime('%H%M%S')}",
        "organization": "Сладуница",
        "maxSuppliers": 10,
        "lines": [{"name": q, "searchQuery": q} for q in query_list]
    }
    process_json_task(pseudo_task)