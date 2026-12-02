# ИИ-агент на GigaCowork для сверки коммунальных платежей за электроэнергию

Навык (`utility-bills-checker`) и системный промпт для платформы **GigaCowork**, выполняющие детерминированную сверку начислений за электроэнергию по торговым точкам с нормативами потребления (кВт·ч и руб. без НДС).

## Итоговые артефакты для сдачи (`deliverables/`)
- `deliverables/agent_skill.zip` — архив навыка (`utility-bills-checker.zip`), `system_prompt.txt` и `INSTALL.md`.
- `deliverables/test_data_and_golden.zip` — синтетические Excel-выгрузки с 11 ловушками, эталон (`etalon.xlsx`) и генератор (`generate_synthetic_data.py`).
- `deliverables/report.pdf` — отчёт (вопросы заказчику, алгоритм сверки, допущения, метрики 3 контрольных прогонов, лог и мотивация).

## Быстрый запуск
    python3 -m venv .venv && source .venv/bin/activate
    pip install openpyxl pytest reportlab
    pytest -v
    python build_deliverables.py
