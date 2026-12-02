# Установка и запуск навыка «Utility Bills Checker» в GigaCowork

## 1. Загрузка навыка через интерфейс GigaCowork

### Шаг 1: Подготовка архива
1. Распакуйте `agent_skill.zip` в любую папку.
2. Внутри вы найдёте:
   - `utility-bills-checker/SKILL.md` — файл навыка
   - `utility-bills-checker/scripts/verify_bills.py` — главный скрипт
   - `utility-bills-checker/references/rules_config.json` — конфиг правил
   - `system_prompt.txt` — системный промпт агента
   - `INSTALL.md` — этот файл

### Шаг 2: Загрузка системного промпта
1. Откройте настройки GigaCowork → раздел «Промпты» или «System Prompt».
2. Скопируйте содержимое `system_prompt.txt` в поле системного промпта.
3. Сохраните.

### Шаг 3: Загрузка навыка (Skill)
1. Откройте настройки GigaCowork → раздел «Навыки» (Skills).
2. Нажмите «Добавить навык».
3. В поле «Файл SKILL.md» загрузите `utility-bills-checker/SKILL.md`.
4. Укажите путь к скрипту: `utility-bills-checker/scripts/verify_bills.py`
5. Сохраните.

## 2. Запуск без текста запроса (автоматический)

После загрузки промпта и навыка:
1. Откройте чат с агентом.
2. Прикрепите три Excel-файла:
   - Начисления (реестр платежей)
   - Нормативы (действующие тарифы)
   - Справочник магазинов
3. **Не пишите текст запроса** — агент автоматически распознает файлы и запустит проверку.
4. Через 10–30 секунд агент ответит краткой сводкой и предложит скачать отчёт.

## 3. Запуск из командной строки (локально)

```bash
# Убедитесь, что openpyxl установлен
.venv/bin/pip install openpyxl

# Запуск проверки
.venv/bin/python utility-bills-checker/scripts/verify_bills.py \
  --charges test_data/nachisleniya.xlsx \
  --norms test_data/normativy.xlsx \
  --stores test_data/spravochnik_magazinov.xlsx \
  --output output/report.xlsx

# С произвольным конфигом правил
.venv/bin/python utility-bills-checker/scripts/verify_bills.py \
  --charges nachisleniya.xlsx \
  --norms normativy.xlsx \
  --stores spravochnik_magazinov.xlsx \
  --output report.xlsx \
  --config utility-bills-checker/references/rules_config.json
```

## 4. Выходной файл

Результат — Excel-файл с тремя листами:
- **Отклонения** — 13 колонок с результатами проверки
- **Реестр исключений** — строки, не прошедшие проверку
- **Журнал решений** — детальный лог по каждой строке

## 5. Параметры CLI

| Параметр | Обязательный | Описание |
|----------|-------------|----------|
| `--charges` | Да | Путь к файлу начислений (.xlsx) |
| `--norms` | Да | Путь к файлу нормативов (.xlsx) |
| `--stores` | Да | Путь к справочнику магазинов (.xlsx) |
| `--output` | Да | Путь к выходному файлу (.xlsx) |
| `--config` | Нет | Путь к JSON-конфигу правил (по умолчанию: references/rules_config.json) |
