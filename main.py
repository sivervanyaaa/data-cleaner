
import pandas as pd

# Читаем исходную таблицу
required_columns = ["name", "email", "phone", "city"]

while True:
    source_file = input("Enter CSV filename: ").strip()

    try:
        df = pd.read_csv(source_file, dtype=str)

        missing_columns = [
            column for column in required_columns
            if column not in df.columns
        ]

        if missing_columns:
            print("Error: Missing columns:", missing_columns)
            continue

        break

    except FileNotFoundError:
        print("Error: File not found. Try again.")

    except pd.errors.EmptyDataError:
        print("Error: The file is empty. Try again.")

    except pd.errors.ParserError:
        print("Error: Invalid CSV format. Try again.")

original_count = len(df)

# Очищаем данные
df["name"] = df["name"].str.strip().str.title()
df["email"] = df["email"].str.strip().str.lower()
df["city"] = df["city"].str.strip().str.title()

df["phone"] = df["phone"].str.strip().str.replace(
    r"[\s().-]", "", regex=True
)


# Удаляем дубликаты
df = df.drop_duplicates()

duplicates_removed = original_count - len(df)

# Шаблон проверки email
email_pattern = r"[^@\s]+@[^@\s]+\.[^@\s]+"

# Проверяем email
valid_mask = df["email"].str.fullmatch(
    email_pattern, na=False
)

# Разделяем записи
valid_df = df[valid_mask]
invalid_df = df[~valid_mask]

# Выводим корректные записи
print("\n--- VALID RECORDS ---")
print(valid_df.head(5).to_string(index=False))

# Выводим некорректные записи
print("\n--- INVALID RECORDS ---")
print(invalid_df.head(5).to_string(index=False))

# Формируем отчёт
print("\n--- REPORT ---")
print("Original records:", original_count)
print("Duplicates removed:", duplicates_removed)
print("Remaining records:", len(df))
print("Valid emails:", len(valid_df))
print("Invalid emails:", len(invalid_df))


# Проверяем пропущенные данные
missing_values = df.isna().sum()

# Выводим количество пропусков
print("\n--- MISSING VALUES ---")
print(missing_values)

# Подсчитываем общее количество пропусков
print("Total missing values:", missing_values.sum())


# Сохраняем корректные записи в CSV
valid_df.to_csv(
    "cleaned_clients.csv",
    index=False,
    encoding="utf-8-sig"
)

# Сохраняем некорректные записи в CSV
invalid_df.to_csv(
    "invalid_clients.csv",
    index=False,
    encoding="utf-8-sig"
)

# Сообщаем об успешном сохранении
print("\n--- EXPORT ---")
print("cleaned_clients.csv created")
print("invalid_clients.csv created")


# Создаём таблицу со статистикой
summary_df = pd.DataFrame({
    "Metric": [
        "Original records",
        "Duplicates removed",
        "Remaining records",
        "Valid emails",
        "Invalid emails",
        "Missing values"
    ],
    "Value": [
        original_count,
        duplicates_removed,
        len(df),
        len(valid_df),
        len(invalid_df),
        missing_values.sum()
    ]
})

# Создаём Excel-файл с тремя листами
with pd.ExcelWriter(
    "clients_report.xlsx",
    engine="openpyxl"
) as writer:

    valid_df.to_excel(
        writer,
        sheet_name="Cleaned Data",
        index=False
    )

    invalid_df.to_excel(
        writer,
        sheet_name="Invalid Data",
        index=False
    )

    summary_df.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

print("clients_report.xlsx created")


# Импортируем инструменты оформления Excel
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Открываем созданный Excel-файл
workbook = load_workbook("clients_report.xlsx")

# Оформляем каждый лист
for sheet in workbook.worksheets:

    # Оформляем заголовки
    for cell in sheet[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )
        cell.alignment = Alignment(
            horizontal="center"
        )

    # Чередуем цвет строк
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if cell.row % 2 == 0:
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="EAF2F8"
                )

    # Настраиваем ширину столбцов
    for column in sheet.columns:
        max_length = 0
        column_letter = get_column_letter(
            column[0].column
        )

        for cell in column:
            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        sheet.column_dimensions[
            column_letter
        ].width = min(max_length + 4, 60)

    # Закрепляем верхнюю строку
    sheet.freeze_panes = "A2"

    # Добавляем фильтры
    sheet.auto_filter.ref = sheet.dimensions

# Сохраняем изменения
workbook.save("clients_report.xlsx")

print("Excel formatting completed")


# Импортируем дату и время
from datetime import datetime

# Формируем текстовый отчёт
report = f"""
DATA CLEANING REPORT
==============================

Generated: {datetime.now():%Y-%m-%d %H:%M:%S}
Source file: {source_file}

PROCESSING RESULTS
------------------------------
Original records: {original_count}
Duplicates removed: {duplicates_removed}
Remaining records: {len(df)}
Valid emails: {len(valid_df)}
Invalid emails: {len(invalid_df)}
Total missing values: {missing_values.sum()}

MISSING VALUES BY COLUMN
------------------------------
{missing_values.to_string()}

GENERATED FILES
------------------------------
cleaned_clients.csv
invalid_clients.csv
clients_report.xlsx

==============================
Processing completed.
"""

# Сохраняем отчёт в текстовый файл
with open("report.txt", "w", encoding="utf-8") as file:
    file.write(report.strip())

print("report.txt created")