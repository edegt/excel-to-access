# Excel → Access

Конвертер Excel-книги в базу Microsoft Access (.accdb).

Каждый лист книги становится таблицей. Имена полей, типы данных,
первичные ключи и связи определяются автоматически по содержимому файла.

## Требования

- Windows
- Python 3.10+
- Microsoft Access Database Engine (ACE) той же разрядности, что и Python.
  Для 64-битного Python нужен `accessdatabaseengine_X64.exe`.

## Установка

```powershell
python -m pip install -r requirements.txt

markdown

Свернуть
Копировать
1
2
3
4
5
6
7
8
9
10
11
12
13
14
15
16
17
18
⌄
⌄
⌄
⌄
markdown
⌄
# Excel → Access

Конвертер Excel-книги в базу Microsoft Access (.accdb).

Каждый лист книги становится таблицей. Имена полей, типы данных,
первичные ключи и связи определяются автоматически по содержимому файла.

## Требования

- Windows
- Python 3.10+
- Microsoft Access Database Engine (ACE) той же разрядности, что и Python.
  Для 64-битного Python нужен `accessdatabaseengine_X64.exe`.

## Установка

```powershell
python -m pip install -r requirements.txt
Использование
powershell
python excel_to_access.py "C:\путь\файл.xlsx"
python excel_to_access.py "C:\путь\файл.xlsx" "C:\путь\база.accdb"

Без второго аргумента база создаётся рядом с Excel-файлом с тем же именем.

Сборка exe
powershell
python -m PyInstaller --clean --onefile --console --hidden-import openpyxl excel_to_access.py

Готовый файл появится в dist\excel_to_access.exe.

Правила преобразования
Пустые строки и столбцы пропускаются, пустые ячейки записываются как NULL.
Тип поля определяется по значениям: Да/Нет, LONG, CURRENCY, DOUBLE, дата, TEXT или MEMO.
Первичный ключ: столбец с именем, содержащим «код», «№», «номер», «id» или «key», без пустых и повторяющихся значений.
Связь создаётся, если в другой таблице есть первичный ключ с таким же именем и типом, а значения столбца в него входят.
Недопустимые для Access символы в именах заменяются пробелом, длина ограничивается 64 символами.
Ограничения
Работает только на Windows с установленным драйвером ACE.
Имена полей, которые не совпадают с ключом другой таблицы, связи не создают.
Лицензия
MIT (см. файл LICENSE).

