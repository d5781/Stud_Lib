- Если при вставке значение не указано — подставляется значение по умолчанию.
- DEFAULT 'значение'
---
**Пример:**
```sql
CREATE TABLE logs (
    id SERIAL PRIMARY KEY,
    message TEXT,
    level VARCHAR(10) DEFAULT 'INFO',
    created_at TIMESTAMP DEFAULT NOW(),
    is_active BOOLEAN DEFAULT TRUE
);
```
```sql
-- Указываем только message — остальные подставятся автоматически
INSERT INTO logs (message) VALUES ('Пользователь вошёл');
-- level = 'INFO', created_at = текущее время, is_active = TRUE
```

---
- `DEFAULT` — **не ограничение целостности**, а свойство колонки
- Может быть константой, выражением (`NOW()`, `CURRENT_USER`) или `NULL`
---
