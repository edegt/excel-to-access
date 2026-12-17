"""
Универсальный конвертер Excel -> Microsoft Access (.accdb).

Каждый лист книги становится таблицей. Имена полей, типы данных,
первичные ключи и связи определяются автоматически по содержимому файла.

Запуск:
    python excel_to_access.py "C:\\путь\\файл.xlsx"
    python excel_to_access.py "C:\\путь\\файл.xlsx" "C:\\путь\\база.accdb"
Или перетащить xlsx-файл на excel_to_access.exe.
"""
import datetime
import numbers
import os
import re
import sys
import traceback

try:
    import pandas as pd
    import pyodbc
    import win32com.client
    import openpyxl  # noqa: F401  нужен pandas для чтения .xlsx
except ImportError as e:
    print(f"Не установлен модуль: {e}")
    print("Выполните: python -m pip install pandas pyodbc pywin32 openpyxl")
    input("Нажмите Enter для выхода...")
    sys.exit(1)

ACE_DRIVER = "{Microsoft Access Driver (*.mdb, *.accdb)}"
DB_LOCALE = ";LANGID=0x0419;CP=1251;COUNTRY=0"  # русский язык, кодовая страница 1251
DB_FORMAT_ACCDB = 64                             # dbVersion120 — формат .accdb

# Дополнительные запросы: список кортежей (имя, SQL). По умолчанию пусто.
QUERIES = []

TEXT_MAX = 255
ACCESS_NAME_MAX = 64
INT_MIN, INT_MAX = -2147483648, 2147483647
YESNO_TRUE = {"да", "yes", "true"}
YESNO_WORDS = YESNO_TRUE | {"нет", "no", "false"}
KEY_NAME_RE = re.compile(r"код|^id$|№|номер|key", re.IGNORECASE)
MONEY_NAME_RE = re.compile(r"залог|оплат|сумм|стоимост|цена|зарплат|price|amount", re.IGNORECASE)
# Символы, которые Access не принимает в именах таблиц и полей (включая неразрывный пробел)
ACCESS_BAD_CHARS_RE = re.compile(r"[.!`\[\]\x00-\x1f\u00a0]")
SQL_TYPES = {"int": "LONG", "double": "DOUBLE", "currency": "CURRENCY",
             "date": "DATETIME", "yesno": "YESNO", "memo": "MEMO"}


# ---------- Вспомогательные функции для значений ----------

def is_empty(v):
    """Пустая ячейка: None, NaN, строка из пробелов."""
    if v is None:
        return True
    if isinstance(v, str):
        return v.strip() == ""
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def is_bool(v):
    return isinstance(v, bool)


def is_number(v):
    return isinstance(v, numbers.Number) and not isinstance(v, bool)


def is_date(v):
    return isinstance(v, (datetime.datetime, datetime.date))


def to_text(v):
    if is_number(v) and float(v).is_integer():
        return str(int(float(v)))
    return str(v).strip()


def to_db(v, kind):
    """Приводит значение ячейки Excel к типу, понятному Access. Пустое -> None (NULL)."""
    if is_empty(v):
        return None
    if kind == "int":
        return int(float(v))
    if kind in ("double", "currency"):
        return float(v)
    if kind == "date":
        return pd.Timestamp(v).to_pydatetime()
    if kind == "yesno":
        if is_bool(v):
            return v
        return str(v).strip().lower() in YESNO_TRUE
    return to_text(v)


# ---------- Имена для Access ----------

def access_name(name, default):
    """Делает имя допустимым для Access: убирает запрещённые символы, обрезает до 64 знаков."""
    s = ACCESS_BAD_CHARS_RE.sub(" ", str(name))
    s = re.sub(r"\s+", " ", s).strip()
    if not s:
        s = default
    return s[:ACCESS_NAME_MAX]


def unique_name(name, used):
    """Добавляет суффикс _2, _3 ..., если имя уже занято (без учёта регистра)."""
    result, n = name, 2
    while result.lower() in used:
        suffix = f"_{n}"
        result = name[:ACCESS_NAME_MAX - len(suffix)] + suffix
        n += 1
    used.add(result.lower())
    return result


# ---------- Определение структуры ----------

def clean_frame(df):
    """Превращает пустые и пробельные ячейки в None и убирает пустые строки и столбцы."""
    df = df.apply(lambda s: s.map(lambda v: None if is_empty(v) else v))
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    return df.reset_index(drop=True)


def infer_kind(name, values):
    """Определяет тип Access по значениям столбца."""
    vals = [v for v in values if not is_empty(v)]
    if not vals:
        return "text", TEXT_MAX
    if all(is_bool(v) or (isinstance(v, str) and v.strip().lower() in YESNO_WORDS)
           for v in vals):
        return "yesno", None
    if all(is_number(v) for v in vals):
        if MONEY_NAME_RE.search(name):
            return "currency", None
        if all(float(v).is_integer() and INT_MIN <= float(v) <= INT_MAX for v in vals):
            return "int", None
        return "double", None
    if all(is_date(v) for v in vals):
        return "date", None
    if max(len(to_text(v)) for v in vals) <= TEXT_MAX:
        return "text", TEXT_MAX
    return "memo", None


def sql_type(col):
    if col["kind"] == "text":
        return f"TEXT({col['size']})"
    return SQL_TYPES[col["kind"]]


def build_schema(sheets):
    """Строит описание таблиц по всем листам книги."""
    tables = []
    used_tables = set()
    for idx, (sheet, raw) in enumerate(sheets.items()):
        df = clean_frame(raw)
        if df.empty:
            continue
        table_name = unique_name(access_name(sheet, f"Лист{idx + 1}"), used_tables)

        columns = []
        used_fields = set()
        for i, src in enumerate(df.columns):
            if not str(src).strip() or str(src).startswith("Unnamed:"):
                raw_name = f"Поле{i + 1}"
            else:
                raw_name = str(src)
            name = unique_name(access_name(raw_name, f"Поле{i + 1}"), used_fields)
            kind, size = infer_kind(name, df[src].tolist())
            columns.append({"src": src, "name": name, "kind": kind, "size": size})

        tables.append({"index": len(tables), "sheet": str(sheet),
                       "table": table_name, "df": df,
                       "columns": columns, "pk": None, "fks": []})

    # Первичный ключ: столбец с ключевым именем, без пустых и повторяющихся значений
    for t in tables:
        for col in t["columns"]:
            if col["kind"] not in ("int", "text") or not KEY_NAME_RE.search(col["name"]):
                continue
            keys = [to_db(v, col["kind"]) for v in t["df"][col["src"]].tolist()]
            if any(k is None for k in keys) or len(set(keys)) != len(keys):
                continue
            t["pk"] = col
            break

    # Связи: столбец с тем же именем, что и ключ другой таблицы, и совпадающими значениями
    for t in tables:
        for col in t["columns"]:
            if col is t["pk"] or col["kind"] not in ("int", "text"):
                continue
            values = [to_db(v, col["kind"]) for v in t["df"][col["src"]].tolist()]
            if all(v is None for v in values):
                continue
            for parent in tables:
                pk = parent["pk"]
                if parent is t or pk is None:
                    continue
                if pk["name"] != col["name"] or pk["kind"] != col["kind"] or pk["size"] != col["size"]:
                    continue
                parent_keys = {to_db(v, pk["kind"]) for v in parent["df"][pk["src"]].tolist()}
                if all(v is None or v in parent_keys for v in values):
                    t["fks"].append((col, parent))
                    break
    return tables


def print_schema(tables):
    for t in tables:
        print(f"\nЛист «{t['sheet']}» -> таблица «{t['table']}», строк: {len(t['df'])}")
        for col in t["columns"]:
            mark = "  [ключ]" if col is t["pk"] else ""
            print(f"    {col['name']}: {sql_type(col)}{mark}")
        for col, parent in t["fks"]:
            print(f"    связь: {col['name']} -> {parent['table']}")


# ---------- Работа с Access ----------

def create_database(path):
    """Создаёт файл .accdb через DAO."""
    dbe = win32com.client.Dispatch("DAO.DBEngine.120")
    db = dbe.CreateDatabase(path, DB_LOCALE, DB_FORMAT_ACCDB)
    db.Close()


def make_create_sql(t):
    parts = [f"[{c['name']}] {sql_type(c)}" for c in t["columns"]]
    if t["pk"]:
        parts.append(f"CONSTRAINT pk_{t['index']} PRIMARY KEY ([{t['pk']['name']}])")
    return f"CREATE TABLE [{t['table']}] (\n  " + ",\n  ".join(parts) + ")"


def load_rows(cur, t):
    cols = t["columns"]
    col_sql = ", ".join(f"[{c['name']}]" for c in cols)
    placeholders = ", ".join("?" for _ in cols)
    rows = []
    for raw in t["df"].itertuples(index=False, name=None):
        rows.append(tuple(to_db(v, c["kind"]) for v, c in zip(raw, cols)))
    if rows:
        cur.executemany(f"INSERT INTO [{t['table']}] ({col_sql}) VALUES ({placeholders})", rows)
    print(f"  «{t['table']}»: записей: {len(rows)}")


def add_relation(cur, t, j, col, parent):
    sql = (f"ALTER TABLE [{t['table']}] ADD CONSTRAINT fk_{t['index']}_{j} "
           f"FOREIGN KEY ([{col['name']}]) REFERENCES [{parent['table']}] ([{parent['pk']['name']}])")
    try:
        cur.execute(sql)
        print(f"  связь создана: {t['table']}.{col['name']} -> {parent['table']}")
    except pyodbc.Error as e:
        print(f"  связь не создана ({t['table']}.{col['name']}): {e}")


# ---------- Основная программа ----------

def pause():
    input("\nНажмите Enter для выхода...")


def write_database(dst, tables):
    """Создаёт таблицы, загружает данные и связи. При ошибке показывает проблемный SQL."""
    conn = pyodbc.connect(f"DRIVER={ACE_DRIVER};DBQ={dst};", autocommit=True)
    cur = conn.cursor()
    current_sql = ""
    try:
        for t in tables:
            current_sql = make_create_sql(t)
            cur.execute(current_sql)
        for t in tables:
            current_sql = f"INSERT INTO [{t['table']}]"
            load_rows(cur, t)
        for t in tables:
            for j, (col, parent) in enumerate(t["fks"]):
                add_relation(cur, t, j, col, parent)
    except pyodbc.Error:
        print("\nОшибка при выполнении SQL:")
        print(current_sql)
        raise
    finally:
        conn.close()


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else input("Путь к Excel-файлу: ")
    src = src.strip().strip('"')
    if not os.path.isfile(src):
        print(f"Файл не найден: {src}")
        pause()
        return

    dst = sys.argv[2].strip('"') if len(sys.argv) > 2 else os.path.splitext(src)[0] + ".accdb"

    print(f"Исходный файл: {src}")
    sheets = pd.read_excel(src, sheet_name=None, dtype=object)
    tables = build_schema(sheets)
    if not tables:
        print("В файле нет листов с данными.")
        pause()
        return

    print_schema(tables)

    print(f"\nСоздаётся база: {dst}")
    if os.path.exists(dst):
        os.remove(dst)
    create_database(dst)

    write_database(dst, tables)

    if QUERIES:
        dbe = win32com.client.Dispatch("DAO.DBEngine.120")
        db = dbe.OpenDatabase(dst)
        for name, sql in QUERIES:
            db.CreateQueryDef(name, sql)
            print(f"  запрос «{name}» создан")
        db.Close()

    print(f"\nГотово: {dst}")
    pause()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        pause()