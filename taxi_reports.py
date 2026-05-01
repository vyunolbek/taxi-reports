#!/usr/bin/env python3
"""
Сборщик отчётов Яндекс Такси из Яндекс Почты.

Подключается к ящику через IMAP, ищет письма с отчётами/чеками
Яндекс Такси за указанный период, парсит суммы трат,
сохраняет HTML каждого письма и генерирует итоговый PDF-отчёт.

Использование:
    python taxi_reports.py --from 2025-04-01 --to 2025-04-30
    python taxi_reports.py --from 2025-04-01 --to 2025-04-30 --output ./отчёты
"""

import argparse
import email
import email.utils
import imaplib
import os
import re
import ssl
import sys
from datetime import datetime, timedelta
from pathlib import Path

import dotenv
from bs4 import BeautifulSoup
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
from playwright.sync_api import sync_playwright
import pikepdf

# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------

IMAP_HOST = "imap.yandex.ru"
IMAP_PORT = 993
MAILBOX = "INBOX"

SEARCH_SUBJECTS = [
    "Яндекс Go",
    "Яндекс Такси",
    "Яндекс.Такси",
    "ЯндексТакси",
    "отчёт о поездке",
    "отчет о поездке",
    "чек за поездку",
    "taxi",
]

SEARCH_FROM = [
    "no-reply@taxi.yandex.ru",
    "noreply@taxi.yandex.ru",
    "@taxi.yandex.ru",
]

AMOUNT_PATTERNS = [
    re.compile(
        r"(\d[\d\s]*(?:[.,]\d{1,2})?)\s*(?:₽|руб\.?|р\.|rub)",
        re.IGNORECASE,
    ),
    re.compile(
        r"(?:₽|руб\.?|р\.)\s*(\d[\d\s]*(?:[.,]\d{1,2})?)",
        re.IGNORECASE,
    ),
    re.compile(
        r'(?:стоимость|сумма|итого|цена|тариф|списано|оплачено|всего)\D{0,20}?(\d[\d\s]*(?:[.,]\d{1,2})?)',
        re.IGNORECASE,
    ),
]

SUMMARY_LABELS = [
    re.compile(r"(?:итого|всего|суммарно|общая сумма|итог)", re.IGNORECASE),
]

# ---------------------------------------------------------------------------
# Шрифт с поддержкой кириллицы (для PDF)
# ---------------------------------------------------------------------------

def _register_cyrillic_font() -> str:
    """Ищет в системе шрифт с поддержкой кириллицы, регистрирует в reportlab."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    candidates = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\times.ttf",
        r"C:\Windows\Fonts\timesnr.ttf",
        r"C:\Windows\Fonts\calibri.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/TTF/DejaVuSans.ttf",
        "/Library/Fonts/Arial.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
    ]
    for path in candidates:
        if os.path.exists(path):
            pdfmetrics.registerFont(TTFont("CyrillicFont", path))
            return "CyrillicFont"
    return "Helvetica"


# ---------------------------------------------------------------------------
# IMAP
# ---------------------------------------------------------------------------

def connect_imap(email_addr: str, password: str) -> imaplib.IMAP4_SSL:
    """Подключение к Яндекс Почте по IMAP."""
    ctx = ssl.create_default_context()
    conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=ctx)
    conn.login(email_addr, password)
    return conn


def search_emails(
    conn: imaplib.IMAP4_SSL,
    date_from: datetime,
    date_to: datetime,
) -> list[dict]:
    """
    Ищет письма Яндекса Такси в заданном диапазоне дат.
    Возвращает список dict с ключами: uid, date, subject, sender, html_body.
    """
    conn.select(MAILBOX, readonly=True)

    date_from_str = date_from.strftime("%d-%b-%Y")
    date_to_str = (date_to + timedelta(days=1)).strftime("%d-%b-%Y")

    status, data = conn.uid(
        "SEARCH", None, f'(SINCE "{date_from_str}" BEFORE "{date_to_str}")'
    )
    if status != "OK":
        return []

    uids = data[0].split()
    if not uids:
        return []

    print(f"Найдено {len(uids)} писем в периоде {date_from:%d.%m.%Y} – {date_to:%d.%m.%Y}")
    print("Фильтруем по теме и отправителю...\n")

    results = []
    for uid in uids:
        status, msg_data = conn.uid("FETCH", uid, "(RFC822)")
        if status != "OK" or msg_data[0] is None:
            continue

        raw_email = msg_data[0][1]
        msg = email.message_from_bytes(raw_email)

        subject = str(
            email.header.make_header(
                email.header.decode_header(msg.get("Subject", ""))
            )
        )

        date_str = msg.get("Date", "")
        date = email.utils.parsedate_to_datetime(date_str)

        sender = str(
            email.header.make_header(
                email.header.decode_header(msg.get("From", ""))
            )
        )

        from_match = any(kw.lower() in sender.lower() for kw in SEARCH_FROM)
        subj_match = any(kw.lower() in subject.lower() for kw in SEARCH_SUBJECTS)

        if not from_match and not subj_match:
            continue

        html_body = _extract_html_body(msg)

        results.append(
            {
                "uid": uid.decode(),
                "date": date,
                "subject": subject,
                "sender": sender,
                "html_body": html_body,
            }
        )
        print(f"  ✓ {date:%d.%m.%Y} | {subject[:70]}")

    results.sort(key=lambda r: r["date"])
    print(f"\nОтобрано {len(results)} писем с отчётами\n")
    return results


# ---------------------------------------------------------------------------
# Извлечение HTML
# ---------------------------------------------------------------------------

def _extract_html_body(msg: email.message.Message) -> str | None:
    """Извлекает HTML-часть из email-сообщения."""
    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            if content_type == "text/html":
                payload = part.get_payload(decode=True)
                if payload:
                    return payload.decode(
                        part.get_content_charset() or "utf-8", errors="replace"
                    )
    else:
        content_type = msg.get_content_type()
        if content_type in ("text/html",):
            payload = msg.get_payload(decode=True)
            if payload:
                return payload.decode(
                    msg.get_content_charset() or "utf-8", errors="replace"
                )
    return None


# ---------------------------------------------------------------------------
# Парсинг сумм
# ---------------------------------------------------------------------------

def parse_amounts(html_body: str | None) -> list[float]:
    """Извлекает все денежные суммы из HTML тела письма."""
    if not html_body:
        return []

    soup = BeautifulSoup(html_body, "lxml")

    structured_amount = _parse_yandex_taxi_html(soup)
    if structured_amount is not None:
        return [structured_amount]

    text = soup.get_text(separator=" ", strip=True)

    amounts = []
    for pattern in AMOUNT_PATTERNS:
        for match in pattern.finditer(text):
            raw = match.group(1).strip()
            try:
                value = _parse_number(raw)
                if value > 0:
                    amounts.append(value)
            except ValueError:
                continue

    if not amounts:
        return []
    if len(amounts) == 1:
        return amounts

    total = _find_total(text)
    if total is not None:
        return [total]

    unique = list(set(round(a, 2) for a in amounts))
    unique.sort()
    return unique


def _parse_yandex_taxi_html(soup: BeautifulSoup) -> float | None:
    """Парсит HTML Яндекс Такси: ищет 'Общая стоимость' и извлекает сумму."""
    for td in soup.find_all("td"):
        text = td.get_text(strip=True)
        if "Общая стоимость" in text:
            value_td = td.find_next_sibling("td")
            if value_td:
                raw = value_td.get_text(strip=True)
                for pat in AMOUNT_PATTERNS:
                    m = pat.search(raw)
                    if m:
                        try:
                            return _parse_number(m.group(1))
                        except ValueError:
                            continue
    return None


def _parse_number(raw: str) -> float:
    """Преобразует строку '1 234,56' или '1 234.56' или '489' во float."""
    cleaned = raw.replace(" ", "").replace("\xa0", "").replace("\u202f", "")
    if "," in cleaned and "." not in cleaned:
        cleaned = cleaned.replace(",", ".")
    elif "." in cleaned and "," in cleaned:
        cleaned = cleaned.replace(" ", "")
        if cleaned.rfind(".") > cleaned.rfind(","):
            cleaned = cleaned.replace(",", "")
        else:
            cleaned = cleaned.replace(".", "").replace(",", ".")
    else:
        cleaned = cleaned.replace(",", ".")
    return float(cleaned)


def _find_total(text: str) -> float | None:
    """Ищет итоговую сумму по контекстным меткам."""
    for label_rx in SUMMARY_LABELS:
        for m in label_rx.finditer(text):
            window = text[m.end(): m.end() + 80]
            for pat in AMOUNT_PATTERNS:
                am = pat.search(window)
                if am:
                    try:
                        return _parse_number(am.group(1))
                    except ValueError:
                        continue
    return None


# ---------------------------------------------------------------------------
# Сохранение HTML
# ---------------------------------------------------------------------------

def save_html_files(emails: list[dict], output_dir: Path) -> list[Path]:
    """Сохраняет HTML-тело каждого письма в отдельный файл."""
    output_dir.mkdir(parents=True, exist_ok=True)
    saved = []
    for i, eml in enumerate(emails, 1):
        if not eml["html_body"]:
            continue
        fname = f"{eml['date']:%Y-%m-%d}_{i:02d}.html"
        fpath = output_dir / fname
        fpath.write_text(eml["html_body"], encoding="utf-8")
        saved.append(fpath)
        print(f"  HTML сохранён: {fname}")
    return saved


# ---------------------------------------------------------------------------
# Генерация PDF
# ---------------------------------------------------------------------------

def generate_pdf(
    emails: list[dict],
    date_from: datetime,
    date_to: datetime,
    output_path: Path,
    output_dir: Path,
) -> None:
    """Рендерит HTML каждого письма в PDF и склеивает с титульной страницей."""
    print("\nГенерация PDF...")

    cover_path = output_dir / "_cover.pdf"
    _generate_cover(emails, date_from, date_to, cover_path)

    email_pdfs = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        for i, eml in enumerate(emails, 1):
            if not eml["html_body"]:
                continue
            tmp = output_dir / f"_email_{i:03d}.pdf"
            try:
                page = browser.new_page()
                page.set_content(eml["html_body"], wait_until="networkidle", timeout=30000)
                page.pdf(
                    path=str(tmp),
                    format="A4",
                    print_background=True,
                    scale=0.75,
                    margin={"top": "0mm", "bottom": "0mm", "left": "0mm", "right": "0mm"},
                )
                page.close()
                email_pdfs.append(tmp)
                print(f"  Отрендерено: поездка {i}/{len(emails)}")
            except Exception as e:
                print(f"  Ошибка рендеринга письма {i}: {e}")
        browser.close()

    if not email_pdfs:
        cover_path.rename(output_path)
        print(f"  PDF сохранён: {output_path}")
        return

    pdf = pikepdf.Pdf.open(str(cover_path))
    for ep in email_pdfs:
        src = pikepdf.Pdf.open(str(ep))
        pdf.pages.extend(src.pages)
        src.close()

    pdf.save(str(output_path))
    pdf.close()

    cover_path.unlink(missing_ok=True)
    for ep in email_pdfs:
        ep.unlink(missing_ok=True)

    print(f"  PDF сохранён: {output_path}")


def _generate_cover(
    emails: list[dict],
    date_from: datetime,
    date_to: datetime,
    output_path: Path,
) -> None:
    """Создаёт титульную страницу с итоговой таблицей."""
    font_name = _register_cyrillic_font()

    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=25 * mm,
        rightMargin=25 * mm,
        topMargin=20 * mm,
        bottomMargin=20 * mm,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "CyrillicTitle",
        parent=styles["Title"],
        fontName=font_name,
        fontSize=18,
        spaceAfter=6,
    )
    heading_style = ParagraphStyle(
        "CyrillicHeading",
        parent=styles["Heading2"],
        fontName=font_name,
        fontSize=13,
        spaceAfter=4,
    )
    normal_style = ParagraphStyle(
        "CyrillicNormal",
        parent=styles["Normal"],
        fontName=font_name,
        fontSize=10,
        spaceAfter=2,
    )

    story = [
        Paragraph("Отчёт по тратам Яндекс Такси", title_style),
        Paragraph(
            f"Период: {date_from:%d.%m.%Y} – {date_to:%d.%m.%Y}",
            heading_style,
        ),
        Paragraph(
            f"Сформирован: {datetime.now():%d.%m.%Y %H:%M}",
            normal_style,
        ),
        Spacer(1, 6 * mm),
    ]

    table_data = [["№", "Дата", "Маршрут / тема", "Сумма (₽)"]]
    grand_total = 0.0

    for i, eml in enumerate(emails, 1):
        amounts = parse_amounts(eml["html_body"])
        amount = max(amounts) if amounts else 0.0
        grand_total += amount
        label = eml["subject"]
        label_short = label.replace("Яндекс Go — отчёт о поездке ", "")
        table_data.append([
            str(i),
            eml["date"].strftime("%d.%m"),
            label_short[:50],
            f"{amount:,.2f}".replace(",", " "),
        ])

    table_data.append(["", "", "ИТОГО:", f"{grand_total:,.2f}".replace(",", " ")])

    col_widths = [14 * mm, 22 * mm, 115 * mm, 44 * mm]
    table = Table(table_data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), font_name),
        ("FONTSIZE", (0, 0), (-1, 0), 10),
        ("FONTSIZE", (0, 1), (-1, -2), 8),
        ("FONTSIZE", (0, -1), (-1, -1), 10),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E6E6E6")),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#FFF3CD")),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (3, 0), (3, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -2), 0.5, colors.HexColor("#CCCCCC")),
        ("LINEBELOW", (0, -2), (-1, -2), 1, colors.black),
        ("LINEABOVE", (0, -1), (-1, -1), 1, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(table)
    doc.build(story)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Сборщик отчётов Яндекс Такси из Яндекс Почты",
    )
    p.add_argument(
        "--from",
        dest="date_from",
        required=True,
        help="Начало периода (ГГГГ-ММ-ДД)",
    )
    p.add_argument(
        "--to",
        dest="date_to",
        required=True,
        help="Конец периода (ГГГГ-ММ-ДД)",
    )
    p.add_argument(
        "--output",
        default="./taxi_reports_output",
        help="Папка для сохранения результатов (по умолчанию ./taxi_reports_output)",
    )
    p.add_argument(
        "--mailbox",
        default=MAILBOX,
        help=f"Папка почты для поиска (по умолчанию {MAILBOX})",
    )
    return p.parse_args()


def load_config() -> tuple[str, str]:
    dotenv.load_dotenv()
    email_addr = os.getenv("YANDEX_EMAIL")
    password = os.getenv("YANDEX_APP_PASSWORD")
    if not email_addr or not password:
        print("Ошибка: не заданы YANDEX_EMAIL или YANDEX_APP_PASSWORD в .env")
        print(
            "Создайте файл .env на основе .env.example и укажите учётные данные."
        )
        print(
            "Пароль приложения создаётся здесь: https://id.yandex.ru/security/app-passwords"
        )
        sys.exit(1)
    return email_addr, password


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    args = parse_args()
    global MAILBOX
    MAILBOX = args.mailbox

    email_addr, password = load_config()

    try:
        date_from = datetime.strptime(args.date_from, "%Y-%m-%d")
        date_to = datetime.strptime(args.date_to, "%Y-%m-%d")
    except ValueError:
        print("Ошибка: даты должны быть в формате ГГГГ-ММ-ДД")
        sys.exit(1)

    if date_from > date_to:
        print("Ошибка: начальная дата позже конечной")
        sys.exit(1)

    output_dir = Path(args.output)

    print(f"Подключение к {IMAP_HOST}...")
    conn = connect_imap(email_addr, password)
    print("Подключено.\n")

    try:
        emails = search_emails(conn, date_from, date_to)
    finally:
        conn.logout()

    if not emails:
        print("Писем с отчётами не найдено.")
        return

    print(f"Сохранение HTML в {output_dir}/html/ ...")
    html_dir = output_dir / "html"
    save_html_files(emails, html_dir)

    pdf_path = output_dir / f"taxi_report_{date_from:%Y%m%d}_{date_to:%Y%m%d}.pdf"
    generate_pdf(emails, date_from, date_to, pdf_path, output_dir)

    total_all = sum(
        max(parse_amounts(e["html_body"])) if parse_amounts(e["html_body"]) else 0
        for e in emails
    )
    print(f"\n{'=' * 50}")
    print(f"  Готово!")
    print(f"  Писем обработано: {len(emails)}")
    print(f"  Общая сумма трат: {total_all:,.2f} ₽")
    print(f"  PDF: {pdf_path}")
    print(f"  HTML: {html_dir}")
    print(f"{'=' * 50}")


if __name__ == "__main__":
    main()
