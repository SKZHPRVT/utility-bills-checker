"""Автотесты для детерминированного ядра сверки коммунальных платежей (GigaCowork Skill)."""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "agent_package" / "utility-bills-checker" / "scripts"))
from verify_bills import DEVIATIONS_HEADERS, normalize_store_id, verify_bills  # noqa: E402


def test_store_id_normalization() -> None:
    cfg = {"to_upper": True, "remove_chars": [" ", "-", "_", "."], "strip_leading_zeros": True}
    assert normalize_store_id("tt-001", cfg) == "TT1"
    assert normalize_store_id("TT 01", cfg) == "TT1"
    assert normalize_store_id("ТТ_001", cfg) == "ТТ1"
    assert normalize_store_id("003", cfg) == "3"


def test_three_runs_reproducibility_and_golden_match(tmp_path: Path) -> None:
    charges = ROOT / "test_data" / "nachisleniya.xlsx"
    norms = ROOT / "test_data" / "normativy.xlsx"
    stores = ROOT / "test_data" / "spravochnik_magazinov.xlsx"
    golden_wb = openpyxl.load_workbook(ROOT / "test_data" / "etalon.xlsx", data_only=True)

    outputs = []
    for i in range(3):
        out = tmp_path / f"run_{i}.xlsx"
        res = verify_bills(charges, norms, stores, out)
        assert res["stats"]["total"] == 28
        outputs.append(openpyxl.load_workbook(out, data_only=True))

    # Проверка 100% воспроизводимости между 3 прогонами и совпадения с эталоном
    for sheet_name in ("Отклонения", "Реестр исключений", "Журнал решений"):
        g_rows = list(golden_wb[sheet_name].iter_rows(values_only=True))
        for wb in outputs:
            assert list(wb[sheet_name].iter_rows(values_only=True)) == g_rows

    # Проверка строгого порядка 13 колонок на листе «Отклонения»
    dev_header = list(outputs[0]["Отклонения"].iter_rows(values_only=True))[0]
    assert list(dev_header) == DEVIATIONS_HEADERS


def test_traps_and_zero_hallucinated_values(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    verify_bills(
        ROOT / "test_data" / "nachisleniya.xlsx",
        ROOT / "test_data" / "normativy.xlsx",
        ROOT / "test_data" / "spravochnik_magazinov.xlsx",
        out,
    )
    wb = openpyxl.load_workbook(out, data_only=True)
    rows = list(wb["Отклонения"].iter_rows(values_only=True))[1:]
    assert len(rows) == 28

    # Граница порога 10.00% (003 за 2026-01) -> В норме
    row_003 = [r for r in rows if r[0] == "003" and r[1] == "2026-01"][0]
    assert row_003[11] == "В норме"
    assert row_003[8] == 10.0

    # Чуть выше порога 10.50% (TT-004 за 2026-01) -> Превышение
    row_004 = [r for r in rows if r[0] == "TT-004" and r[1] == "2026-01"][0]
    assert row_004[11] == "Превышение"

    # Версия v2 норматива для TT-001 за 2026-02
    row_001_feb = [r for r in rows if r[0] == "TT-001" and r[1] == "2026-02"][0]
    assert row_001_feb[6] == 2
    assert row_001_feb[11] == "В норме"

    # Никаких выдуманных значений для «Требуется уточнение» и «Исключение: ...»
    for r in rows:
        if r[11] not in ("В норме", "Превышение"):
            assert r[4] is None and r[5] is None and r[7] is None and r[9] is None


def test_shuffled_columns_and_custom_sheet_name(tmp_path: Path) -> None:
    """Скрипт находит колонки по заголовкам, а не по номеру, даже при лишних колонках и другом имени листа."""
    src_charges = openpyxl.load_workbook(ROOT / "test_data" / "nachisleniya.xlsx", data_only=True)
    ws_old = src_charges.active
    old_rows = list(ws_old.iter_rows(values_only=True))

    wb_new = openpyxl.Workbook()
    ws_new = wb_new.active
    ws_new.title = "Выгрузка_Биллинг_Custom"
    # Переставляем колонки в обратном порядке и добавляем лишнюю колонку
    for r in old_rows:
        reversed_row = ["ЛИШНЯЯ_КОЛОНКА"] + list(reversed(r))
        ws_new.append(reversed_row)

    shuffled_path = tmp_path / "shuffled_charges.xlsx"
    wb_new.save(shuffled_path)

    out = tmp_path / "shuffled_out.xlsx"
    res = verify_bills(
        shuffled_path,
        ROOT / "test_data" / "normativy.xlsx",
        ROOT / "test_data" / "spravochnik_magazinov.xlsx",
        out,
    )
    assert res["stats"] == {"total": 28, "ok": 13, "exceeded": 5, "exceptions": 3, "clarify": 7}
