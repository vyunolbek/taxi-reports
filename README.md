# Yandex Taxi Reports

Собирает отчёты Яндекс Такси из Яндекс Почты за указанный период, рендерит их в PDF и суммирует траты.

## Возможности

- Подключение к Яндекс Почте через IMAP
- Поиск писем от `no-reply@taxi.yandex.ru` с темой «Яндекс Go — отчёт о поездке»
- Рендеринг HTML каждого письма в PDF (как скриншот)
- Склейка всех отчётов в один PDF с титульной страницей и итоговой суммой
- Сохранение HTML каждого письма отдельно

## Установка

### 1. Клонировать репозиторий

```bash
git clone https://github.com/YOUR_USER/taxi-reports.git
cd taxi-reports
```

### 2. Установить зависимости Python

```bash
pip install -r requirements.txt
```

### 3. Установить Chromium для Playwright

```bash
python -m playwright install chromium
```

### 4. Настроить учётные данные Яндекс Почты

Скопируйте `.env.example` в `.env` и заполните:

```env
YANDEX_EMAIL=your_email@yandex.ru
YANDEX_APP_PASSWORD=ваш_пароль_приложения
```

**Пароль приложения** создаётся в [Яндекс ID → Безопасность → Пароли приложений](https://id.yandex.ru/security/app-passwords).

## Использование

```bash
python taxi_reports.py --from 2026-04-01 --to 2026-04-30
```

### Аргументы

| Аргумент | Обязательный | Описание |
|----------|:-----------:|----------|
| `--from` | Да | Начало периода (ГГГГ-ММ-ДД) |
| `--to` | Да | Конец периода (ГГГГ-ММ-ДД) |
| `--output` | Нет | Папка для сохранения (по умолчанию `./taxi_reports_output`) |
| `--mailbox` | Нет | Папка почты для поиска (по умолчанию `INBOX`) |

### Примеры

```bash
# За апрель 2026
python taxi_reports.py --from 2026-04-01 --to 2026-04-30

# В указанную папку
python taxi_reports.py --from 2026-03-01 --to 2026-03-31 --output ./март
```

## Результат

В папке `taxi_reports_output/`:
- `taxi_report_ГГГГММДД_ГГГГММДД.pdf` — PDF с титульной страницей (таблица, итог) и всеми отчётами
- `html/` — HTML-файлы каждого письма

## Интеграция с OpenCode AI

В репозитории есть скилл для OpenCode — положите `.opencode/skills/taxi-report/SKILL.md` из `.opencode/` в ваш проект, и агент сможет собирать отчёты по голосовой команде:

> «Собери отчёты такси за апрель»

## Зависимости

- Python 3.10+
- Playwright (Chromium)
- BeautifulSoup4
- ReportLab
- pikepdf
