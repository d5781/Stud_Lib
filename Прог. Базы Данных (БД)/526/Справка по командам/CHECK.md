---
tags:
---
---

- Позволяет задать **любое логическое выражение**, которое должно быть истинным для каждой строки
- CHECK (*условие*)
**Пример:**
```sql
CREATE TABLE products (
    id SERIAL PRIMARY KEY,
    name VARCHAR(100),
    price NUMERIC CHECK (price > 0),              -- цена должна быть положительной
    discount NUMERIC CHECK (discount BETWEEN 0 AND 100),  -- скидка 0-100%
    age INT CHECK (age >= 18),                     -- только взрослые
    status VARCHAR(20) CHECK (status IN ('active', 'blocked', 'pending')),
    created_at TIMESTAMP CHECK (created_at <= NOW())  -- не из будущего
);
```
---
CHECK на уровне таблицы (может ссылаться на несколько колонок)
 ```sql
 CREATE TABLE events (
    start_time TIMESTAMP,
    end_time TIMESTAMP,
    CHECK (end_time > start_time)  -- конец должен быть позже начала
);
 ```
- Выражение должно возвращать `TRUE` или `NULL` (NULL считается допустимым!)
- Нельзя использовать подзапросы и функции, зависящие от текущей даты (кроме `NOW()` в некоторых случаях)
- В PostgreSQL 12+ можно создавать **невалидируемые** CHECK: `NOT VALID`
---
 