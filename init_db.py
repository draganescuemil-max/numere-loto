import sqlite3
from pathlib import Path
from datetime import date, datetime

from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "loto.db"
FILE_649 = BASE_DIR / "Arhiva 6 din 49.xlsm"
FILE_JOKER = BASE_DIR / "Arhiva joker.xlsx"
FILE_540 = BASE_DIR / "Arhiva 5 din 40.xlsx"


def norm_date(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    text = str(value).strip()
    return text


def parse_ro_date(text: str) -> str:
    if not text:
        return ""
    parts = text.split(",", 1)
    if len(parts) == 2:
        text = parts[1].strip()
    tokens = text.split()
    if len(tokens) < 3:
        return text
    day = tokens[0]
    month_name = tokens[1].lower()
    year_token = tokens[-1]
    year = "".join(ch for ch in year_token if ch.isdigit())
    month_map = {
        "ianuarie": 1,
        "februarie": 2,
        "martie": 3,
        "aprilie": 4,
        "mai": 5,
        "iunie": 6,
        "iulie": 7,
        "august": 8,
        "septembrie": 9,
        "octombrie": 10,
        "noiembrie": 11,
        "decembrie": 12,
    }
    month = month_map.get(month_name)
    if month is None:
        return text
    try:
        d = int(day)
        y = int(year)
    except ValueError:
        return text
    return f"{d:02d}/{month:02d}/{y:04d}"


def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    cur.executescript(
        """
        DROP TABLE IF EXISTS draws_649;
        DROP TABLE IF EXISTS draws_joker;
        DROP TABLE IF EXISTS draws_540;

        CREATE TABLE draws_649 (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            game_date TEXT,
            n1 INTEGER,
            n2 INTEGER,
            n3 INTEGER,
            n4 INTEGER,
            n5 INTEGER,
            n6 INTEGER
        );

        CREATE TABLE draws_joker (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            game_date TEXT,
            n1 INTEGER,
            n2 INTEGER,
            n3 INTEGER,
            n4 INTEGER,
            n5 INTEGER,
            joker INTEGER
        );

        CREATE TABLE draws_540 (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            game_date TEXT,
            n1 INTEGER,
            n2 INTEGER,
            n3 INTEGER,
            n4 INTEGER,
            n5 INTEGER,
            n6 INTEGER
        );
        """
    )

    # 6 din 49
    if FILE_649.exists():
        wb = load_workbook(FILE_649, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue
            nums = row[1:7]
            if any(n is None for n in nums):
                continue
            try:
                nums_int = [int(n) for n in nums]
            except (TypeError, ValueError):
                continue
            game_date = norm_date(row[0])
            cur.execute(
                "INSERT INTO draws_649 (game_date,n1,n2,n3,n4,n5,n6) VALUES (?,?,?,?,?,?,?)",
                [game_date] + nums_int,
            )

    # Joker
    if FILE_JOKER.exists():
        wb = load_workbook(FILE_JOKER, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[7] is None:
                continue
            main_nums = row[1:6]
            joker_num = row[6]
            if any(n is None for n in main_nums) or joker_num is None:
                continue
            try:
                main_int = [int(n) for n in main_nums]
                joker_int = int(joker_num)
            except (TypeError, ValueError):
                continue
            if any(n < 1 or n > 45 for n in main_int) or joker_int < 1 or joker_int > 20:
                continue
            game_date = norm_date(row[7])
            cur.execute(
                "INSERT INTO draws_joker (game_date,n1,n2,n3,n4,n5,joker) VALUES (?,?,?,?,?,?,?)",
                [game_date] + main_int + [joker_int],
            )

    # 5 din 40 (se extrag 6 numere din coloanele B-G)
    if FILE_540.exists():
        wb = load_workbook(FILE_540, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue
            nums = row[1:7]
            if any(n is None for n in nums):
                continue
            try:
                nums_int = [int(n) for n in nums]
            except (TypeError, ValueError):
                continue
            cell_val = row[0]
            if isinstance(cell_val, (datetime, date)):
                game_date = norm_date(cell_val)
            else:
                game_date = parse_ro_date(str(cell_val))
            cur.execute(
                "INSERT INTO draws_540 (game_date,n1,n2,n3,n4,n5,n6) VALUES (?,?,?,?,?,?,?)",
                [game_date] + nums_int,
            )

    conn.commit()
    conn.close()


if __name__ == "__main__":
    init_db()
    print(f"Baza de date a fost (re)creată la {DB_PATH}.")
