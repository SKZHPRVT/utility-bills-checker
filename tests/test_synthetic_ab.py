"""Синтетический стресс-тест, A/B-сравнение порогов и аудит упаковки архивов для AI-3."""

from __future__ import annotations

import json
import random
import sys
import zipfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "agent_package" / "utility-bills-checker" / "scripts"))
from verify_bills import DEVIATIONS_HEADERS, verify_bills  # noqa: E402


def test_ab_threshold_sensitivity(tmp_path: Path) -> None:
    """A/B-эксперимент по порогу превышения (5% vs 10% vs 15%) на контрольном наборе."""
    base_cfg = json.loads(
        (ROOT / "agent_package" / "utility-bills-checker" / "references" / "rules_config.json").read_text(encoding="utf-8")
    )
    results = {}
    for thr in (0.05, 0.10, 0.15):
        cfg_file = tmp_path / f"cfg_{int(thr * 100)}.json"
        cfg = {**base_cfg, "deviation_threshold": thr}
        cfg_file.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        res = verify_bills(
            ROOT / "test_data" / "nachisleniya.xlsx",
            ROOT / "test_data" / "normativy.xlsx",
            ROOT / "test_data" / "spravochnik_magazinov.xlsx",
            tmp_path / f"out_{int(thr * 100)}.xlsx",
            config_path=cfg_file,
        )
        results[thr] = res["stats"]

    # Чем выше порог, тем меньше флагов превышения (строгая монотонность)
    assert results[0.05]["exceeded"] >= results[0.10]["exceeded"] >= results[0.15]["exceeded"]
    # Исключения и уточнения не зависят от порога превышения
    assert results[0.05]["exceptions"] == results[0.10]["exceptions"] == results[0.15]["exceptions"] == 3
    assert results[0.05]["clarify"] == results[0.10]["clarify"] == results[0.15]["clarify"] == 7


def test_synthetic_150_random_rows_invariants(tmp_path: Path) -> None:
    """150 синтетических строк (норма, превышения, мусор, пропуски, дубли, единицы) соблюдают все инварианты."""
    rng = random.Random(2026)

    wb_stores = openpyxl.Workbook()
    ws_s = wb_stores.active
    ws_s.append(["ID магазина", "Название"])
    for i in range(1, 6):
        ws_s.append([f"TT-00{i}", f"Магазин {i}"])
    p_stores = tmp_path / "stores.xlsx"
    wb_stores.save(p_stores)

    wb_norms = openpyxl.Workbook()
    ws_n = wb_norms.active
    ws_n.append(["ID магазина", "Период", "Норматив потребления, кВт·ч", "Единица измерения", "Норматив суммы, руб.", "Версия", "Действует с"])
    for i in range(1, 6):
        ws_n.append([f"TT-00{i}", "2026-01", 3000.0, "кВт·ч", 21000.0, 1, "2026-01-01"])
    p_norms = tmp_path / "norms.xlsx"
    wb_norms.save(p_norms)

    wb_ch = openpyxl.Workbook()
    ws_c = wb_ch.active
    ws_c.append(["ID магазина", "Период", "Потребление", "Единица измерения", "Сумма без НДС", "Номер документа", "Тип начисления"])
    id_variants = ["TT-001", "tt 002", "003", "TT_04", "TT-005", "UNKNOWN-99", None]
    units = ["кВт·ч", "кВтч", "кВт", "Гкал"]
    for idx in range(150):
        sid = rng.choice(id_variants)
        per = rng.choice(["2026-01", "2026-05", None])
        cons = rng.choice([2800.0, 3300.0, 3300.01, 4200.0, None])
        unit = rng.choice(units)
        rub = round(cons * 7.0, 2) if cons is not None else None
        ctype = rng.choice(["Основное", "Основное", "Перерасчёт"])
        ws_c.append([sid, per, cons, unit, rub, f"DOC-{idx}", ctype])
    p_ch = tmp_path / "charges.xlsx"
    wb_ch.save(p_ch)

    p_out = tmp_path / "out.xlsx"
    res = verify_bills(p_ch, p_norms, p_stores, p_out)
    st = res["stats"]
    assert st["total"] == 150
    assert st["ok"] + st["exceeded"] + st["exceptions"] + st["clarify"] == 150

    out_wb = openpyxl.load_workbook(p_out, data_only=True)
    rows = list(out_wb["Отклонения"].iter_rows(values_only=True))
    assert list(rows[0]) == DEVIATIONS_HEADERS
    for r in rows[1:]:
        if r[11] not in ("В норме", "Превышение"):
            assert r[4] is None and r[5] is None and r[7] is None and r[9] is None


def test_deliverables_archives_and_pdf_integrity() -> None:
    """Проверка содержимого deliverables/agent_skill.zip, test_data_and_golden.zip и report.pdf."""
    deliv = ROOT / "deliverables"
    with zipfile.ZipFile(deliv / "agent_skill.zip") as zf:
        names = set(zf.namelist())
        assert names == {"utility-bills-checker.zip", "system_prompt.txt", "INSTALL.md"}
        # Внутри нет тестовых данных и кэшей
        assert not any("test_data" in n or "__pycache__" in n for n in names)

    with zipfile.ZipFile(deliv / "test_data_and_golden.zip") as zf:
        names = set(zf.namelist())
        assert names == {
            "nachisleniya.xlsx",
            "normativy.xlsx",
            "spravochnik_magazinov.xlsx",
            "etalon.xlsx",
            "generate_synthetic_data.py",
        }

    pdf_bytes = (deliv / "report.pdf").read_bytes()
    assert pdf_bytes.startswith(b"%PDF-") and len(pdf_bytes) > 10_000
