# Структура

CREATE TABLE *имя_таблицы* (
    колонка1 ТИП ОГРАНИЧЕНИЯ,
    колонка2 ТИП ОГРАНИЧЕНИЯ,
    ...
);

- **`CREATE TABLE`** — SQL-команда «создать таблицу»
- **`users`** — имя таблицы (придумываете вы)
- **`(` ... `)`** — внутри скобок перечисляются все колонки
- **`;`** в конце — обязательна, говорит PostgreSQL «выполняй команду»
-

# Пример использования

CREATE TABLE users (
    id SERIAL PRIMARY KEY,
    name VARCHAR(100) NOT NULL,
    email VARCHAR(150) UNIQUE,
    created_at TIMESTAMP DEFAULT NOW()
);

- ID(имя колонки) SERIAL PRIMARY KEY - ОГРАНИЧЕНИЯ