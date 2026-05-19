#!/usr/bin/env python3
"""
Student Communication Generator

Reads course program from Google Sheets or XLSX,
generates messages for students via Claude API,
and saves them as a Google Doc on Drive.

Usage:
    python generate_messages.py --xlsx path/to/file.xlsx --type lecture
    python generate_messages.py --sheet-id 1BxiM... --type weekly --info "дедлайн дз у п'ятницю"
    python generate_messages.py  # interactive mode
"""

import os
import sys
import argparse
from datetime import datetime
from typing import Optional

from dotenv import load_dotenv

load_dotenv()

# ── Types of messages ─────────────────────────────────────────────────────────

MESSAGE_TYPES = {
    "lecture":   "анонс наступної лекції",
    "recording": "сповіщення про вивантаження запису лекції",
    "homework":  "нагадування про домашнє завдання / дедлайн",
    "weekly":    "тижневий дайджест",
}

# ── Spreadsheet reading ───────────────────────────────────────────────────────

def read_xlsx(path: str) -> dict:
    import openpyxl
    wb = openpyxl.load_workbook(path)
    return _extract_from_workbook(wb)


def read_gsheet(sheet_id: str) -> dict:
    import gspread
    from google.oauth2.service_account import Credentials

    creds_path = os.environ.get("GOOGLE_CREDENTIALS_FILE", "credentials.json")
    creds = Credentials.from_service_account_file(
        creds_path,
        scopes=[
            "https://spreadsheets.google.com/feeds",
            "https://www.googleapis.com/auth/drive",
        ],
    )
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(sheet_id)
    return _extract_from_gsheet(sh)


def _extract_from_workbook(wb) -> dict:
    data = {}

    if "Live program" in wb.sheetnames:
        ws = wb["Live program"]
        rows = list(ws.iter_rows(values_only=True))
        lectures = []
        for row in rows[1:]:
            if any(c is not None for c in row):
                lectures.append({
                    "week":             row[0],
                    "date":             str(row[2]) if row[2] else None,
                    "format":           row[3],
                    "topic":            row[4],
                    "speaker":          row[5] or row[6],
                    "has_presentation": bool(row[9]),
                    "recording":        row[10] if row[10] and str(row[10]).startswith("http") else None,
                })
        data["live_program"] = [l for l in lectures if l.get("topic")]

    if "Програма 2Н 2024" in wb.sheetnames:
        ws = wb["Програма 2Н 2024"]
        rows = list(ws.iter_rows(values_only=True))
        detailed = []
        for row in rows[1:]:
            if row[0] and row[6]:  # week + topic
                detailed.append({
                    "week":        row[0],
                    "weekday":     row[2],
                    "type":        row[3],
                    "speaker":     row[4],
                    "pres_link":   row[5],
                    "topic":       row[6],
                    "description": row[9],
                    "location":    row[11],
                })
        data["detailed_program"] = detailed

    if "Матеріали курсу" in wb.sheetnames:
        ws = wb["Матеріали курсу"]
        data["materials"] = [
            {"name": row[0], "link": str(row[1]).strip()}
            for row in ws.iter_rows(values_only=True)
            if row[0] and row[1] and str(row[1]).startswith("http")
        ]

    return data


def _extract_from_gsheet(sh) -> dict:
    data = {}

    try:
        ws = sh.worksheet("Live program")
        all_rows = ws.get_all_values()
        lectures = []
        for row in all_rows[1:]:
            row += [""] * max(0, 11 - len(row))
            if any(row):
                lectures.append({
                    "week":             row[0],
                    "date":             row[2],
                    "format":           row[3],
                    "topic":            row[4],
                    "speaker":          row[5] or row[6],
                    "has_presentation": row[9] in ("TRUE", "1", True),
                    "recording":        row[10] if row[10].startswith("http") else None,
                })
        data["live_program"] = [l for l in lectures if l.get("topic")]
    except Exception as e:
        print(f"Warning: could not read 'Live program' sheet: {e}")

    try:
        ws = sh.worksheet("Матеріали курсу")
        rows = ws.get_all_values()
        data["materials"] = [
            {"name": r[0], "link": r[1].strip()}
            for r in rows if len(r) >= 2 and r[0] and r[1].startswith("http")
        ]
    except Exception:
        pass

    return data


# ── Message generation ────────────────────────────────────────────────────────

def _format_program(data: dict) -> str:
    lines = []
    for l in data.get("live_program", []):
        line = f"  • Тиждень {l['week']}, {l['date']}: [{l['format']}] «{l['topic']}» — {l['speaker']}"
        if l.get("recording"):
            line += f"\n    Запис: {l['recording']}"
        lines.append(line)
    return "\n".join(lines) if lines else "—"


def _format_materials(data: dict) -> str:
    items = data.get("materials", [])
    if not items:
        return "—"
    return "\n".join(f"  • {m['name']}: {m['link']}" for m in items)


def _load_examples(message_type: str) -> str:
    examples_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "examples.txt")
    if not os.path.exists(examples_path):
        return ""

    type_headers = {
        "lecture":   "## ТИП: анонс наступної лекції",
        "reminder":  "## ТИП: нагадування в день заняття",
        "recording": "## ТИП: сповіщення про вивантаження запису лекції",
        "homework":  "## ТИП: нагадування про домашнє завдання / дедлайн",
        "weekly":    "## ТИП: тижневий дайджест",
    }

    header = type_headers.get(message_type)
    if not header:
        return ""

    with open(examples_path, encoding="utf-8") as f:
        content = f.read()

    sections = content.split("## ТИП:")
    for section in sections:
        if section.strip().startswith(header.replace("## ТИП: ", "")):
            examples = section.strip()
            # Strip the section header line, keep only example blocks
            lines = examples.split("\n", 1)
            return lines[1].strip() if len(lines) > 1 else ""

    return ""


def generate_message(message_type: str, course_data: dict, extra_info: str = "") -> str:
    import anthropic

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise EnvironmentError("ANTHROPIC_API_KEY not set. Add it to .env file.")

    client = anthropic.Anthropic(api_key=api_key)

    examples = _load_examples(message_type)
    examples_block = f"""
Ось приклади повідомлень у потрібному стилі (з попередніх курсів):

{examples}

---
""" if examples else ""

    prompt = f"""Ти — проєктна менеджерка освітньої програми KSE (Kyiv School of Economics) \
з курсу «Вступ до цифрового бізнесу».
Твоє завдання — написати повідомлення студентам типу: **{MESSAGE_TYPES[message_type]}**.
{examples_block}
Програма курсу (Live program):
{_format_program(course_data)}

Матеріали курсу (посилання на записи):
{_format_materials(course_data)}

Додаткова інформація від менеджера:
{extra_info.strip() if extra_info.strip() else "—"}

Вимоги:
- Мова: українська
- Тон: дружній і теплий, але діловий — як від людини, не від бота; копіюй стиль з прикладів вище
- Формат: готове повідомлення для розсилки студентам (Telegram або email)
- Для анонсу лекції: включи дату, тему, спікера та де відбудеться (якщо є)
- Для запису: включи назву лекції та посилання
- Для дз/дедлайну: включи що саме здати і до коли
- Для тижневого дайджесту: короткий огляд що було + що буде наступного тижня
- Не пиши пояснень і коментарів — лише саме повідомлення

Повідомлення:"""

    response = client.messages.create(
        model="claude-opus-4-7",
        max_tokens=1024,
        messages=[{"role": "user", "content": prompt}],
    )
    return response.content[0].text.strip()


# ── Google Doc output ─────────────────────────────────────────────────────────

def create_google_doc(title: str, content: str, folder_id: Optional[str] = None) -> str:
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build

    creds_path = os.environ.get("GOOGLE_CREDENTIALS_FILE", "credentials.json")
    creds = Credentials.from_service_account_file(
        creds_path,
        scopes=[
            "https://www.googleapis.com/auth/documents",
            "https://www.googleapis.com/auth/drive",
        ],
    )

    docs  = build("docs",  "v1", credentials=creds)
    drive = build("drive", "v3", credentials=creds)

    doc    = docs.documents().create(body={"title": title}).execute()
    doc_id = doc["documentId"]

    docs.documents().batchUpdate(
        documentId=doc_id,
        body={"requests": [{"insertText": {"location": {"index": 1}, "text": content}}]},
    ).execute()

    if folder_id:
        file    = drive.files().get(fileId=doc_id, fields="parents").execute()
        parents = ",".join(file.get("parents", []))
        drive.files().update(
            fileId=doc_id,
            addParents=folder_id,
            removeParents=parents,
            fields="id, parents",
        ).execute()

    return f"https://docs.google.com/document/d/{doc_id}/edit"


def save_locally(title: str, content: str) -> str:
    filename = title.replace(" ", "_").replace(":", "-").replace("/", "-") + ".txt"
    with open(filename, "w", encoding="utf-8") as f:
        f.write(content)
    return filename


# ── Interactive mode ──────────────────────────────────────────────────────────

def interactive_mode() -> argparse.Namespace:
    print("\n=== Генератор повідомлень для студентів ===\n")

    print("Джерело таблиці:")
    print("  1. XLSX файл")
    print("  2. Google Sheets (по ID)")
    src = input("Вибір [1/2]: ").strip()

    args = argparse.Namespace(
        xlsx=None, sheet_id=None, type=None, info="", folder_id=None, local=False
    )

    if src == "1":
        args.xlsx = input("Шлях до XLSX файлу: ").strip()
    else:
        args.sheet_id = input("Google Sheets ID (з URL): ").strip()

    print("\nТип повідомлення:")
    for i, (key, label) in enumerate(MESSAGE_TYPES.items(), 1):
        print(f"  {i}. {label}")
    choice = input("Вибір [1-4]: ").strip()
    keys = list(MESSAGE_TYPES.keys())
    args.type = keys[int(choice) - 1] if choice.isdigit() and 1 <= int(choice) <= 4 else "lecture"

    args.info = input("\nДодаткова інформація (дедлайн, конкретна тема тощо): ").strip()

    save = input("\nЗберегти у Google Doc? [y/N]: ").strip().lower()
    if save != "y":
        args.local = True
    else:
        args.folder_id = input("ID папки на Google Drive (залиш пустим для кореня): ").strip() or None

    return args


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Generate student messages from course spreadsheet"
    )
    parser.add_argument("type", nargs="?", choices=list(MESSAGE_TYPES.keys()),
                        help="Message type")
    parser.add_argument("--xlsx",      help="Path to XLSX file")
    parser.add_argument("--sheet-id",  help="Google Sheets ID")
    parser.add_argument("--info",      help="Extra context (deadline, topic, etc.)", default="")
    parser.add_argument("--folder-id", help="Google Drive folder ID for the output doc")
    parser.add_argument("--local",     action="store_true",
                        help="Save as local .txt instead of Google Doc")

    args = parser.parse_args()

    # Interactive mode if nothing provided
    if not args.type and not args.xlsx and not args.sheet_id:
        args = interactive_mode()
    elif not args.type:
        parser.error("Вкажи тип повідомлення як перший аргумент")
    elif not args.xlsx and not args.sheet_id:
        parser.error("Вкажи --xlsx або --sheet-id")

    # Read spreadsheet
    if args.xlsx:
        print(f"\nЧитаю таблицю з файлу: {args.xlsx}")
        course_data = read_xlsx(args.xlsx)
    else:
        print(f"\nЧитаю таблицю з Google Sheets: {args.sheet_id}")
        course_data = read_gsheet(args.sheet_id)

    lectures_found = len(course_data.get("live_program", []))
    print(f"Знайдено занять: {lectures_found}")

    # Generate message
    print(f"Генерую: {MESSAGE_TYPES[args.type]}...")
    message = generate_message(args.type, course_data, args.info)

    print("\n" + "─" * 60)
    print(message)
    print("─" * 60 + "\n")

    # Save output
    timestamp = datetime.now().strftime("%Y-%m-%d")
    title = f"[{timestamp}] {MESSAGE_TYPES[args.type].capitalize()}"

    if args.local:
        path = save_locally(title, message)
        print(f"Збережено локально: {path}")
    else:
        try:
            url = create_google_doc(title, message, getattr(args, "folder_id", None))
            print(f"Google Doc створено: {url}")
        except Exception as e:
            print(f"Google Docs недоступний ({e})\nЗберігаю локально...")
            path = save_locally(title, message)
            print(f"Збережено локально: {path}")


if __name__ == "__main__":
    main()
