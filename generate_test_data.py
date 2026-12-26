import pandas as pd
import random

random.seed(42)

records = []

# Создаём 9000 записей
for i in range(9000):

    name = f"Client {i + 1}"
    email = f"client{i + 1}@example.com"
    phone = f"555{i:07d}"

    city = random.choice([
        "London",
        "Berlin",
        "Paris",
        "New York",
        "Madrid"
    ])

    # Создаём неправильные email
    if i % 10 == 0:
        email = email.replace("@", "")

    # Создаём пропущенные телефоны
    if i % 20 == 0:
        phone = ""

    records.append({
        "name": name,
        "email": email,
        "phone": phone,
        "city": city
    })

# Добавляем 1000 дубликатов
records.extend(records[:1000])

# Перемешиваем записи
random.shuffle(records)

# Создаём таблицу
df = pd.DataFrame(records)

# Сохраняем тестовую базу
df.to_csv(
    "test_clients.csv",
    index=False,
    encoding="utf-8-sig"
)

print("Test file created!")
print("Total records:", len(df))